using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Controls;
using System.Windows.Documents;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using NovaOffice.Calc.Engine;
using NovaOffice.Writer.Editing;
using NovaOffice.Writer.IO;
using NovaOffice.Writer.Model;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace NovaOffice.Writer.Tests;

/// <summary>Lo que antes se perdía al abrir documentos de Word, y las referencias y la correspondencia.</summary>
public class ReferencesTests
{
    private static void AssertValid(byte[] bytes)
    {
        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var errors = new OpenXmlValidator(FileFormatVersions.Office2019).Validate(doc).Select(e => $"{e.Path?.XPath}: {e.Description}").ToList();
        Assert.True(errors.Count == 0, string.Join("\n", errors.Take(10)));
    }

    private static byte[] Docx(Action<MainDocumentPart, W.Body> build)
    {
        var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            var body = new W.Body();
            main.Document = new W.Document(body);
            build(main, body);
        }
        return ms.ToArray();
    }

    private static W.TableCell Cell(string text, W.MergedCellValues? merge = null, int span = 1)
    {
        var properties = new W.TableCellProperties();
        if (span > 1) properties.Append(new W.GridSpan { Val = span });
        if (merge is { } m) properties.Append(new W.VerticalMerge { Val = m });
        return new W.TableCell(properties, new W.Paragraph(new W.Run(new W.Text(text))));
    }

    private static Table MergedTable(out WriterDocumentModel model)
    {
        var bytes = Docx((_, body) => body.Append(new W.Table(
            new W.TableProperties(), new W.TableGrid(new W.GridColumn { Width = "2000" }, new W.GridColumn { Width = "2000" }, new W.GridColumn { Width = "2000" }),
            new W.TableRow(Cell("A", W.MergedCellValues.Restart), Cell("B"), Cell("C")),
            new W.TableRow(Cell("", W.MergedCellValues.Continue), Cell("D", span: 2)),
            new W.TableRow(Cell("E"), Cell("F"), Cell("G"))), new W.Paragraph()));
        model = DocxReader.Read(bytes);
        return model.Document.Blocks.OfType<Table>().Single();
    }

    private static string Shape(Table table) => string.Join("|", table.RowGroups[0].Rows.Select(r => string.Join(",", r.Cells.Select(c =>
        new TextRange(c.ContentStart, c.ContentEnd).Text.Trim() + (c.RowSpan > 1 ? "↓" + c.RowSpan : "") + (c.ColumnSpan > 1 ? "→" + c.ColumnSpan : "")))));

    [Fact]
    public void Las_celdas_combinadas_en_vertical_se_conservan() => Sta.Run(() =>
    {
        var table = MergedTable(out var model);
        Assert.Equal("A↓2,B,C|D→2|E,F,G", Shape(table));
        var bytes = DocxWriter.ToBytes(model);
        AssertValid(bytes);
        Assert.Equal("A↓2,B,C|D→2|E,F,G", Shape(DocxReader.Read(bytes).Document.Blocks.OfType<Table>().Single()));
    });

    [Fact]
    public void Insertar_y_eliminar_filas_y_columnas_respeta_las_celdas_combinadas() => Sta.Run(() =>
    {
        void Check(string cell, Action<EditorController> action, string expected)
        {
            var table = MergedTable(out var model);
            var rtb = new RichTextBox { Document = model.Document };
            var editor = new EditorController(rtb, model, () => "Prueba");
            var target = table.RowGroups[0].Rows.SelectMany(r => r.Cells).First(c => new TextRange(c.ContentStart, c.ContentEnd).Text.Trim() == cell);
            rtb.Selection.Select(target.ContentStart.GetInsertionPosition(LogicalDirection.Forward), target.ContentStart.GetInsertionPosition(LogicalDirection.Forward));
            action(editor);
            Assert.Equal(expected, Shape(table));
        }
        Check("B", e => e.InsertRow(below: true), "A↓3,B,C|,|D→2|E,F,G");
        Check("A", e => e.DeleteRow(), "A,D→2|E,F,G");
        Check("D", e => e.DeleteRow(), "A,B,C|E,F,G");
        Check("E", e => e.InsertColumn(right: true), "A↓2,,B,C|,D→2|E,,F,G");
        Check("B", e => e.InsertColumn(right: true), "A↓2,B,,C|D→3|E,F,,G");
        Check("A", e => e.DeleteColumn(), "B,C|D→2|F,G");
        Check("C", e => e.DeleteColumn(), "A↓2,B|D|E,F");
    });

    [Fact]
    public void Un_documento_con_imagenes_EMF_o_desconocidas_se_abre_y_las_conserva() => Sta.Run(() =>
    {
        var emf = CreateEmf();
        var strange = Encoding.ASCII.GetBytes("esto no es una imagen");
        var model = WriterDocumentModel.CreateBlank();
        var p = (Paragraph)model.Document.Blocks.FirstBlock;
        p.Inlines.Add(ImageFactory.CreateInline(emf, "image/x-emf", 100, 50));
        p.Inlines.Add(ImageFactory.CreateInline(strange, "image/x-wmf", 100, 50));
        var images = StyleSet.Descendants(((Paragraph)DocxReader.Read(DocxWriter.ToBytes(DocxReader.Read(DocxWriter.ToBytes(model)))).Document.Blocks.FirstBlock).Inlines)
            .OfType<InlineUIContainer>().Select(c => (Image)c.Child).ToList();
        Assert.Equal(new[] { "image/x-emf", "image/x-wmf" }, images.Select(i => ((ImageData)i.Tag).ContentType));
        Assert.Equal(emf, ((ImageData)images[0].Tag).Bytes);
        Assert.Equal(strange, ((ImageData)images[1].Tag).Bytes);
        Assert.NotNull(NovaOffice.UI.Imaging.ImageLoader.TryLoad(emf));
        Assert.Null(NovaOffice.UI.Imaging.ImageLoader.TryLoad(strange));
        Assert.All(images, i => Assert.NotNull(i.Source));
    });

    [Fact]
    public void Notas_al_final_citas_y_bibliografia_van_y_vuelven() => Sta.Run(() =>
    {
        var model = WriterDocumentModel.CreateBlank();
        var rtb = new RichTextBox { Document = model.Document };
        var editor = new EditorController(rtb, model, () => "Prueba");
        ((Paragraph)model.Document.Blocks.FirstBlock).Inlines.Add(new Run("Texto"));
        rtb.Selection.Select(model.Document.ContentEnd, model.Document.ContentEnd);
        editor.InsertFootnote().Text = "al pie";
        editor.InsertFootnote(endnote: true).Text = "al final";
        editor.InsertFootnote(endnote: true).Text = "otra";
        var source = new BibliographySource("Pér24", SourceKind.Book, "Pérez, Ana María; Gómez, Luis", "Historia", "2024", "Taller", "Santo Domingo");
        editor.SetSources(new[] { source });
        editor.InsertCitation(source);
        editor.InsertOrUpdateBibliography();

        var bytes = DocxWriter.ToBytes(model);
        AssertValid(bytes);
        var back = DocxReader.Read(bytes);
        Assert.Equal(new[] { ("1", "al pie", false), ("i", "al final", true), ("ii", "otra", true) }, back.Footnotes.Select(f => (f.Label, f.Text, f.IsEndnote)));
        Assert.Equal(source, Assert.Single(back.Sources));
        var citation = WriterDocumentModel.AllInlines(back.Document.Blocks).OfType<Run>().Single(r => r.Tag is CitationReference);
        Assert.Equal("(Pérez y Gómez, 2024)", citation.Text);
        var section = back.Document.Blocks.OfType<Section>().Single(WriterProps.GetIsBibliography);
        Assert.Contains("Pérez, A. M. y Gómez, L. (2024). Historia. Santo Domingo: Taller.", new TextRange(section.ContentStart, section.ContentEnd).Text);
        // Guardar otra vez no la duplica.
        Assert.Single(DocxReader.Read(DocxWriter.ToBytes(back)).Document.Blocks.OfType<Section>());

        var second = new EditorController(new RichTextBox { Document = back.Document }, back, () => "Prueba");
        second.SetSources(new[] { source with { Year = "2025" } });
        Assert.Contains("2025", new TextRange(back.Document.ContentStart, back.Document.ContentEnd).Text);
        Assert.DoesNotContain("2024", new TextRange(back.Document.ContentStart, back.Document.ContentEnd).Text);
    });

    [Fact]
    public void Un_campo_de_Word_partido_en_trozos_es_un_solo_campo() => Sta.Run(() =>
    {
        W.Run Char(W.FieldCharValues type) => new(new W.FieldChar { FieldCharType = type });
        var bytes = Docx((_, body) => body.Append(new W.Paragraph(
            new W.Run(new W.Text("Hola ") { Space = SpaceProcessingModeValues.Preserve }), Char(W.FieldCharValues.Begin), new W.Run(new W.FieldCode(" MERGEFIELD ")), new W.Run(new W.FieldCode("Nombre \\* MERGEFORMAT")),
            Char(W.FieldCharValues.Separate), new W.Run(new W.Text("«Nom")), new W.Run(new W.RunProperties(new W.Bold()), new W.Text("bre»")), Char(W.FieldCharValues.End), new W.Run(new W.Text(".")))));
        var runs = WriterDocumentModel.AllInlines(DocxReader.Read(bytes).Document.Blocks).OfType<Run>().ToList();
        Assert.Equal(new[] { "Hola ", "«Nombre»", "." }, runs.Select(r => r.Text));
        Assert.Equal(new MergeField("Nombre"), runs[1].Tag);
    });

    [Fact]
    public void Combinar_correspondencia_crea_una_carta_por_fila() => Sta.Run(() =>
    {
        var sheet = new Worksheet("Datos");
        foreach (var (r, c, v) in new (int, int, object)[] { (0, 0, "Nombre"), (0, 1, "Saldo"), (1, 0, "Ana & Luis"), (1, 1, 1500.5), (2, 0, "Pedro"), (2, 1, 20.0) })
            sheet.Set(new CellRef(r, c), new Cell { Value = v });
        var data = MergeData.FromSheet("clientes.xlsx", sheet);
        Assert.Equal(new[] { "Nombre", "Saldo" }, data.Fields);

        var model = WriterDocumentModel.CreateBlank();
        var p = (Paragraph)model.Document.Blocks.FirstBlock;
        p.Inlines.Add(new Run("Estimado "));
        p.Inlines.Add(new Run("«nombre»") { Tag = new MergeField("nombre") });
        p.Inlines.Add(new Run(", debe "));
        p.Inlines.Add(new Run("«Saldo»") { Tag = new MergeField("Saldo") });
        p.Inlines.Add(new Run("«Ciudad»") { Tag = new MergeField("Ciudad") });
        var list = new List(new ListItem(model.NewParagraph(StyleSet.NormalId, "Primero"))) { MarkerStyle = System.Windows.TextMarkerStyle.Decimal };
        model.Document.Blocks.Add(list);
        Assert.Equal(new[] { "Ciudad" }, MailMerge.MissingFields(model, data));

        var bytes = MailMerge.Combine(model, data.Records);
        AssertValid(bytes);
        var merged = DocxReader.Read(bytes);
        var letters = merged.Document.Blocks.OfType<Paragraph>().Where(x => WriterDocumentModel.PlainText(x).Length > 0).ToList();
        Assert.Equal(new[] { "Estimado Ana & Luis, debe 1500.5", "Estimado Pedro, debe 20" }, letters.Select(WriterDocumentModel.PlainText));
        Assert.Equal(new[] { false, true }, letters.Select(l => l.BreakPageBefore));
        Assert.All(merged.Document.Blocks.OfType<List>(), l => Assert.Equal(1, l.StartIndex));
        Assert.Equal(2, merged.Document.Blocks.OfType<List>().Count());
    });

    [Fact]
    public void Escribir_pegado_a_una_nota_no_pierde_el_texto() => Sta.Run(() =>
    {
        var model = WriterDocumentModel.CreateBlank();
        var rtb = new RichTextBox { Document = model.Document };
        var editor = new EditorController(rtb, model, () => "Prueba");
        ((Paragraph)model.Document.Blocks.FirstBlock).Inlines.Add(new Run("Hola"));
        rtb.Selection.Select(model.Document.ContentEnd, model.Document.ContentEnd);
        var note = editor.InsertFootnote();
        // Con el cursor justo tras la marca.
        rtb.Selection.Select(note.Marker.ContentEnd, note.Marker.ContentEnd);
        if (!FootnoteController.TypeBesideMarker(rtb, "x")) rtb.Selection.Text = "x";
        model.RenumberFootnotes();
        Assert.Equal("Hola1x", WriterDocumentModel.PlainText((Paragraph)model.Document.Blocks.FirstBlock));

        note.Marker.Text = "1 y más"; // escrito dentro de la marca (por ejemplo, al pegar)
        Assert.Contains("y más", WriterDocumentModel.PlainText((Paragraph)DocxReader.Read(DocxWriter.ToBytes(model)).Document.Blocks.FirstBlock));
        model.RenumberFootnotes();
        Assert.Equal("Hola1 y másx", WriterDocumentModel.PlainText((Paragraph)model.Document.Blocks.FirstBlock));
    });

    private static byte[] CreateEmf()
    {
        var dc = CreateEnhMetaFileW(IntPtr.Zero, null, IntPtr.Zero, null);
        Rectangle(dc, 5, 5, 200, 100);
        var meta = CloseEnhMetaFile(dc);
        var bytes = new byte[GetEnhMetaFileBits(meta, 0, null)];
        GetEnhMetaFileBits(meta, (uint)bytes.Length, bytes);
        DeleteEnhMetaFile(meta);
        return bytes;
    }

    [DllImport("gdi32.dll", CharSet = CharSet.Unicode)] private static extern IntPtr CreateEnhMetaFileW(IntPtr dc, string? file, IntPtr area, string? description);
    [DllImport("gdi32.dll")] private static extern bool Rectangle(IntPtr dc, int left, int top, int right, int bottom);
    [DllImport("gdi32.dll")] private static extern IntPtr CloseEnhMetaFile(IntPtr dc);
    [DllImport("gdi32.dll")] private static extern uint GetEnhMetaFileBits(IntPtr meta, uint size, byte[]? data);
    [DllImport("gdi32.dll")] private static extern bool DeleteEnhMetaFile(IntPtr meta);
}
