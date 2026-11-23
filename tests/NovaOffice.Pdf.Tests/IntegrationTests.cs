using System.Windows;
using System.Windows.Documents;
using NovaOffice.Calc.Engine;
using NovaOffice.Calc.Engine.IO;
using NovaOffice.Calc.Views;
using NovaOffice.Core.Data;
using NovaOffice.Core.Modules;
using NovaOffice.Pdf.Conversion;
using NovaOffice.Pdf.Engine.Editing;
using NovaOffice.Pdf.Engine.Pdfium;
using NovaOffice.Proofing;
using NovaOffice.Slides.Engine;
using NovaOffice.Slides.Engine.IO;
using NovaOffice.Slides.Rendering;
using NovaOffice.Writer.IO;
using NovaOffice.Writer.Model;
using NovaOffice.Writer.Printing;

namespace NovaOffice.Pdf.Tests;

/// <summary>Exportación desde los otros módulos, conversiones de PDF y el documento de NovaPDF.</summary>
public class IntegrationTests
{
    [Fact]
    public void NovaWriter_exporta_marcadores_vinculos_y_comentarios()
    {
        byte[] bytes = Array.Empty<byte>();
        Sta.Run(() =>
        {
            var model = WriterDocumentModel.CreateBlank();
            model.Document.Blocks.Clear();
            model.Document.Blocks.Add(model.NewParagraph(StyleSet.Heading1Id, "Introducción general"));
            var body = model.NewParagraph(StyleSet.NormalId, "Más información en el ");
            body.Inlines.Add(new Hyperlink(new Run("sitio web")) { NavigateUri = new Uri("https://example.org/info") });
            body.Inlines.Add(new Run(" de la empresa."));
            model.Document.Blocks.Add(body);
            var second = model.NewParagraph(StyleSet.Heading2Id, "Detalles del proyecto");
            second.BreakPageBefore = true;
            model.Document.Blocks.Add(second);
            var note = model.NewParagraph(StyleSet.NormalId, "Presupuesto aprobado en noviembre.");
            model.Document.Blocks.Add(note);
            model.Comments.Add(new DocComment(1, "Ana", DateTime.Now, "Confirmar cifra", note.ContentStart, note.ContentEnd));

            bytes = WriterPdfExport.Export(model, new PdfExportOptions { Comments = true }, "Informe.docx");
        });
        using var doc = PdfiumDocument.Load(bytes);
        Assert.Equal(2, doc.PageCount);
        Assert.Contains("Introducción general", doc.GetPageText(0));
        var marks = doc.GetBookmarks();
        Assert.Equal("Introducción general", marks[0].Title);
        Assert.Equal("Detalles del proyecto", marks[0].Children[0].Title);
        Assert.Equal(1, marks[0].Children[0].PageIndex);
        var hit = doc.Search("sitio web", false, false)[0].Rects[0];
        Assert.Equal("https://example.org/info", doc.GetLinkAt(0, new Point(hit.X + hit.Width / 2, hit.Y + hit.Height / 2))?.Uri);
        var comment = Assert.Single(PdfiumEditing.ListAnnotations(doc, 1), a => a.Subtype == "Text");
        Assert.Equal("Confirmar cifra", comment.Contents);
        Assert.Equal("Ana", comment.Author);
        Assert.Equal("Informe", doc.GetMetadata("Title"));
    }

    [Fact]
    public void NovaWriter_respeta_el_intervalo_de_paginas()
    {
        byte[] bytes = Array.Empty<byte>();
        Sta.Run(() =>
        {
            var model = WriterDocumentModel.CreateBlank();
            model.Document.Blocks.Clear();
            for (var i = 1; i <= 3; i++)
            {
                var p = model.NewParagraph(StyleSet.NormalId, $"Contenido de la página {i}");
                p.BreakPageBefore = i > 1;
                model.Document.Blocks.Add(p);
            }
            bytes = WriterPdfExport.Export(model, new PdfExportOptions { FromPage = 2, ToPage = 3, PdfA = true }, "Rango.docx");
        });
        using var doc = PdfiumDocument.Load(bytes);
        Assert.Equal(2, doc.PageCount);
        Assert.Contains("página 2", doc.GetPageText(0));
        Assert.Contains("/GTS_PDFA1", System.Text.Encoding.Latin1.GetString(bytes));
    }

    [Fact]
    public void NovaCalc_exporta_todas_las_hojas_y_ajusta_a_una_pagina()
    {
        byte[] all = Array.Empty<byte>(), fit = Array.Empty<byte>();
        Sta.Run(() =>
        {
            var wb = Workbook.CreateBlank();
            var ventas = wb.Sheets[0];
            ventas.Name = "Ventas";
            ventas.Set(new CellRef(0, 0), new Cell { Value = "Mes" });
            ventas.Set(new CellRef(0, 1), new Cell { Value = "Total" });
            ventas.Set(new CellRef(1, 0), new Cell { Value = "Noviembre" });
            ventas.Set(new CellRef(1, 1), new Cell { Value = 1250.5 });
            var wide = new Worksheet("Ancha");
            wb.Sheets.Add(wide);
            for (var c = 0; c < 40; c++)
            for (var r = 0; r < 500; r++)
                wide.Set(new CellRef(r, c), new Cell { Value = r * 100 + c });
            wb.Engine.RecalculateAll();
            all = CalcPdfExport.Export(wb, ventas, null, new PdfExportOptions { CalcScope = "workbook" }, "Libro.xlsx");
            fit = CalcPdfExport.Export(wb, wide, null, new PdfExportOptions { CalcScope = "sheet", CalcFitToPage = true }, "Libro.xlsx");
        });
        using (var doc = PdfiumDocument.Load(all))
        {
            Assert.True(doc.PageCount > 2);
            Assert.Contains("Noviembre", doc.GetPageText(0));
            Assert.Equal(new[] { "Ventas", "Ancha" }, doc.GetBookmarks().Select(b => b.Title));
        }
        using (var doc = PdfiumDocument.Load(fit))
        {
            Assert.Equal(1, doc.PageCount);
            Assert.Contains("49939", doc.GetPageText(0)); // última celda (fila 500, columna 40)
        }
    }

    [Fact]
    public void NovaSlides_exporta_diapositivas_notas_y_documento()
    {
        byte[] slides = Array.Empty<byte>(), notes = Array.Empty<byte>(), handouts = Array.Empty<byte>();
        var presentation = SlidesTemplates.Create("slides.negocio");
        Sta.Run(() =>
        {
            slides = SlidesPdfExport.Export(presentation, new PdfExportOptions(), "Negocio.pptx");
            notes = SlidesPdfExport.Export(presentation, new PdfExportOptions { SlidesLayout = "notes" }, "Negocio.pptx");
            handouts = SlidesPdfExport.Export(presentation, new PdfExportOptions { SlidesLayout = "handouts", HandoutsPerPage = 6 }, "Negocio.pptx");
        });
        using (var doc = PdfiumDocument.Load(slides))
        {
            Assert.Equal(presentation.Slides.Count, doc.PageCount);
            Assert.Equal(960, doc.GetPageSize(0).Width, 1);
            Assert.Equal(540, doc.GetPageSize(0).Height, 1);
            Assert.Contains(presentation.Slides[0].TitleText.Split(' ')[0], doc.GetPageText(0));
            Assert.Equal(presentation.Slides.Count, doc.GetBookmarks().Count);
        }
        using (var doc = PdfiumDocument.Load(notes))
        {
            Assert.Equal(presentation.Slides.Count, doc.PageCount);
            Assert.Equal(612, doc.GetPageSize(0).Width, 1);
            var withNotes = presentation.Slides.Select((s, i) => (s, i)).First(x => x.s.Notes.Length > 10);
            Assert.Contains(withNotes.s.Notes.Split(' ')[0], doc.GetPageText(withNotes.i));
        }
        using (var doc = PdfiumDocument.Load(handouts)) Assert.Equal((presentation.Slides.Count + 5) / 6, doc.PageCount);
    }

    [Fact]
    public void Convertir_pdf_a_word_excel_y_powerpoint()
    {
        byte[] source = Array.Empty<byte>();
        Sta.Run(() =>
        {
            var wb = Workbook.CreateBlank();
            var s = wb.Sheets[0];
            string[] head = { "Producto", "Cantidad", "Precio" };
            for (var c = 0; c < 3; c++) s.Set(new CellRef(0, c), new Cell { Value = head[c] });
            s.Set(new CellRef(1, 0), new Cell { Value = "Arroz" });
            s.Set(new CellRef(1, 1), new Cell { Value = 25.0 });
            s.Set(new CellRef(1, 2), new Cell { Value = 1250.75 });
            s.ColumnWidths[0] = 160;
            s.ColumnWidths[1] = 120;
            s.ColumnWidths[2] = 120;
            source = CalcPdfExport.Export(wb, s, null, new PdfExportOptions(), "Tabla.xlsx");
        });
        byte[] docx = Array.Empty<byte>(), xlsx = Array.Empty<byte>(), pptx = Array.Empty<byte>();
        Sta.Run(() =>
        {
            using var doc = PdfiumDocument.Load(source);
            docx = PdfConverters.ToDocx(doc, "Tabla");
            xlsx = PdfConverters.ToXlsx(doc, "Tabla");
            pptx = PdfConverters.ToPptx(doc, source, "Tabla");
        });
        Sta.Run(() =>
        {
            var model = DocxReader.Read(docx);
            Assert.Contains("Arroz", new TextRange(model.Document.ContentStart, model.Document.ContentEnd).Text);
        });
        var book = XlsxReader.Read(xlsx);
        var cells = book.Sheets[0].UsedRange!.Value;
        var values = new List<object?>();
        for (var r = cells.Row1; r <= cells.Row2; r++)
        for (var c = cells.Col1; c <= cells.Col2; c++)
            values.Add(book.Sheets[0].Get(new CellRef(r, c))?.Value);
        Assert.Contains("Arroz", values);
        Assert.Contains(25.0, values);
        Assert.Contains(1250.75, values);
        var deck = PptxReader.Read(pptx);
        Assert.Single(deck.Slides);
        Assert.Contains(deck.Slides[0].Elements.OfType<ShapeElement>(), e => e.Text.PlainText.Contains("Arroz"));
        Assert.Contains(deck.Slides[0].Elements, e => e is PictureElement);
    }

    [Theory]
    [InlineData("1.250.000", 1250000.0)]
    [InlineData("1,250.75", 1250.75)]
    [InlineData("1.250,75", 1250.75)]
    [InlineData("RD$ 3,500", 3500.0)]
    [InlineData("45%", 0.45)]
    [InlineData("(200)", -200.0)]
    [InlineData("12,5", 12.5)]
    public void Numeros_del_pdf_se_reconocen(string text, double expected) =>
        Assert.Equal(expected, PdfConverters.ParseNumber(text)!.Value, 6);

    [Fact]
    public void Texto_no_numerico_queda_como_texto() => Assert.Null(PdfConverters.ParseNumber("Noviembre 2026"));

    private static PdfServices Services()
    {
        var folder = Path.Combine(Path.GetTempPath(), "NovaPdfTests", Guid.NewGuid().ToString("N"));
        var db = new NovaDatabase(new Core.Storage.AppPaths(folder).DatabaseFile);
        var settings = new AppSettings();
        return new PdfServices
        {
            Proofing = new ProofingService(Path.Combine(folder, "Diccionarios"), new DictionaryStore(db), settings),
            Settings = () => settings,
            SaveSettings = _ => { },
        };
    }

    [Fact]
    public void Documento_pdf_deshace_y_rehace_cambios()
    {
        Sta.Run(() =>
        {
            var document = new PdfDocument(EditingTests.Sample(2), null, Services());
            Assert.False(document.IsDirty);
            Assert.True(document.ApplyPdfium("Girar", d => d.SetRotation(0, 1)));
            Assert.True(document.ApplyPdfium("Eliminar", d => d.DeletePage(1)));
            Assert.True(document.IsDirty);
            Assert.Equal(1, document.Pdfium.PageCount);
            Assert.True(document.Undo.Undo());
            Assert.Equal(2, document.Pdfium.PageCount);
            Assert.True(document.Undo.Undo());
            Assert.Equal(0, document.Pdfium.GetRotation(0));
            Assert.True(document.Undo.Redo());
            Assert.Equal(1, document.Pdfium.GetRotation(0));
            document.Dispose();
        });
    }

    [Fact]
    public async Task Guardar_un_pdf_abierto_con_contrasena_lo_vuelve_a_proteger()
    {
        var protectedBytes = PdfSecurity.Protect(EditingTests.Sample(1), new PdfProtection("clave", "clave", true, true, true, true, true));
        var path = Path.Combine(Path.GetTempPath(), $"nova-protegido-{Guid.NewGuid():N}.pdf");
        try
        {
            Exception? error = null;
            var thread = new Thread(() =>
            {
                try
                {
                    var document = new PdfDocument(PdfSecurity.RemoveProtection(protectedBytes, "clave"), path, Services(), password: "clave");
                    var task = document.SaveToAsync(path, CancellationToken.None);
                    var frame = new System.Windows.Threading.DispatcherFrame();
                    task.ContinueWith(_ => frame.Continue = false, TaskScheduler.Default);
                    System.Windows.Threading.Dispatcher.PushFrame(frame);
                    if (task.Exception is { } failure) throw failure.InnerException ?? failure;
                    document.Dispose();
                }
                catch (Exception ex) { error = ex; }
            });
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
            thread.Join();
            Assert.Null(error);
            var saved = await File.ReadAllBytesAsync(path);
            Assert.True(PdfiumDocument.NeedsPassword(saved));
            using var reopened = PdfiumDocument.Load(saved, "clave");
            Assert.Contains("García", reopened.GetPageText(0));
        }
        finally
        {
            File.Delete(path);
        }
    }
}
