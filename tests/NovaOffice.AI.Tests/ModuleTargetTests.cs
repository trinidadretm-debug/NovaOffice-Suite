using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using NovaOffice.Calc;
using NovaOffice.Calc.Engine;
using NovaOffice.Core.Data;
using NovaOffice.Core.Modules;
using NovaOffice.Core.Storage;
using NovaOffice.Pdf;
using NovaOffice.Pdf.Engine.Writing;
using NovaOffice.Proofing;
using NovaOffice.Slides;
using NovaOffice.Slides.Engine;
using NovaOffice.Writer;
using NovaOffice.Writer.Model;

namespace NovaOffice.AI.Tests;

/// <summary>Lo que el asistente aplica en cada módulo, y que Ctrl+Z lo deshace.</summary>
public class ModuleTargetTests
{
    private static (ProofingService Proofing, AppSettings Settings) Services()
    {
        var folder = Path.Combine(Path.GetTempPath(), "NovaAiTests", Guid.NewGuid().ToString("N"));
        var db = new NovaDatabase(new AppPaths(folder).DatabaseFile);
        var settings = new AppSettings();
        return (new ProofingService(Path.Combine(AppContext.BaseDirectory, "Dictionaries"), new DictionaryStore(db), settings), settings);
    }

    [Fact]
    public void NovaWriter_corrige_y_traduce_conservando_negritas_y_se_deshace()
    {
        Sta.Run(() =>
        {
            var (proofing, settings) = Services();
            var model = WriterDocumentModel.CreateBlank();
            var p = (Paragraph)model.Document.Blocks.FirstBlock;
            p.Inlines.Add(new Run("Hola "));
            p.Inlines.Add(new Run("mundo") { FontWeight = FontWeights.Bold });
            p.Inlines.Add(new Run(", esto es un herror."));
            var doc = new WriterDocument(model, null, new WriterServices { Proofing = proofing, Settings = () => settings, SaveSettings = _ => { } });
            IAssistantTarget target = doc;
            var view = (FrameworkElement)doc.View;
            view.Measure(new Size(1000, 800));
            view.Arrange(new Rect(0, 0, 1000, 800));

            Assert.Contains("Hola mundo", target.GetDocumentText(1000));
            Assert.Equal(1, target.ApplyCorrections(new[] { new TextCorrection("herror", "error", "") }, selectionOnly: false));
            Assert.Contains("un error.", target.GetDocumentText(1000));

            var segments = target.GetTranslationSegments(false);
            Assert.Equal("<r0>Hola </r0><r1>mundo</r1><r2>, esto es un error.</r2>", Assert.Single(segments));
            target.ApplyTranslation(new[] { "<r0>Hello </r0><r1>world</r1><r2>, this is a mistake.</r2>" }, false);
            Assert.Contains("Hello world, this is a mistake.", target.GetDocumentText(1000));
            var bold = WriterDocumentModel.AllInlines(model.Document.Blocks).OfType<Run>().Single(r => r.Text == "world");
            Assert.Equal(FontWeights.Bold, bold.FontWeight);

            Assert.True(doc.UndoRedo.Undo());
            Assert.Contains("Hola mundo, esto es un error.", target.GetDocumentText(1000));

            target.InsertText("Párrafo nuevo de la IA.");
            Assert.Contains("Párrafo nuevo de la IA.", target.GetDocumentText(1000));
        });
    }

    [Fact]
    public void NovaCalc_escribe_formulas_traduce_textos_y_se_deshace()
    {
        Sta.Run(() =>
        {
            var (proofing, settings) = Services();
            var wb = Workbook.CreateBlank();
            var s = wb.Sheets[0];
            s.Set(new CellRef(0, 1), new Cell { Value = 10.0 });
            s.Set(new CellRef(1, 1), new Cell { Value = 20.0 });
            s.Set(new CellRef(2, 1), new Cell { Value = 12.5 });
            s.Set(new CellRef(1, 2), new Cell { Value = "Ventas de noviembre" });
            wb.Engine.RecalculateAll();
            var doc = new CalcDocument(wb, null, new CalcServices { Proofing = proofing, Settings = () => settings, SaveSettings = _ => { } });
            var calc = (IFormulaAssistantTarget)doc;
            _ = doc.View;

            Assert.Equal("A1", calc.ActiveCellAddress);
            Assert.Contains("B2=20", calc.DescribeSheet(10));
            calc.SetActiveCellFormula("=SUMA(B1:B3)");
            Assert.Equal(42.5, s.ValueAt(new CellRef(0, 0)));
            Assert.Contains("SUMA", calc.ActiveCellFormula);
            Assert.Throws<InvalidOperationException>(() => calc.SetActiveCellFormula("=SUMA(B1:"));

            IAssistantTarget target = doc;
            var segments = target.GetTranslationSegments(false);
            Assert.Equal("Ventas de noviembre", Assert.Single(segments));
            target.ApplyTranslation(new[] { "November sales" }, false);
            Assert.Equal("November sales", s.Get(new CellRef(1, 2))!.Value);
            Assert.True(doc.Undo.Undo());
            Assert.Equal("Ventas de noviembre", s.Get(new CellRef(1, 2))!.Value);
            Assert.True(doc.Undo.Undo());
            Assert.Null(s.Get(new CellRef(0, 0))?.Formula);
        });
    }

    [Fact]
    public void NovaSlides_crea_diapositivas_notas_y_traduce()
    {
        Sta.Run(() =>
        {
            var (proofing, settings) = Services();
            var doc = new SlidesDocument(Presentation.CreateBlank(), null, new SlidesServices { Proofing = proofing, Settings = () => settings, SaveSettings = _ => { } });
            _ = doc.View;
            var slides = (IPresentationAssistantTarget)doc;
            slides.AddSlides(new[]
            {
                new OutlineSlide("Energía solar en casa", new[] { "Propuesta 2026" }, "Saludo inicial."),
                new OutlineSlide("Beneficios", new[] { "Ahorro mensual", "Menos apagones" }, "Explicar el ahorro."),
            });
            Assert.Equal(2, doc.Presentation.Slides.Count); // la diapositiva vacía inicial se sustituye
            Assert.Equal("Beneficios", doc.Presentation.Slides[1].TitleText);
            Assert.Contains("Menos apagones", doc.Presentation.Slides[1].Elements.OfType<ShapeElement>().Single(e => e.Role == PlaceholderRole.Body).Text.PlainText);
            Assert.Equal("Explicar el ahorro.", doc.Presentation.Slides[1].Notes);

            slides.SetCurrentSlideNotes("Notas redactadas por la IA.");
            Assert.Equal("Notas redactadas por la IA.", doc.Presentation.Slides[0].Notes);

            IAssistantTarget target = doc;
            var segments = target.GetTranslationSegments(false);
            Assert.Contains("Beneficios", segments);
            target.ApplyTranslation(segments.Select(x => x == "Beneficios" ? "Benefits" : x).ToList(), false);
            Assert.Equal("Benefits", doc.Presentation.Slides[1].TitleText);
            Assert.True(doc.UndoRedo.Undo());
            Assert.Equal("Beneficios", doc.Presentation.Slides[1].TitleText);
        });
    }

    [Fact]
    public void NovaPdf_traduce_en_su_sitio_y_guarda_notas()
    {
        Sta.Run(() =>
        {
            var (proofing, settings) = Services();
            var canvas = new Canvas { Width = 816, Height = 1056, Background = System.Windows.Media.Brushes.White };
            var text = new TextBlock { Text = "Informe de ventas", FontSize = 28 };
            Canvas.SetLeft(text, 72);
            Canvas.SetTop(text, 72);
            canvas.Children.Add(text);
            canvas.Measure(new Size(816, 1056));
            canvas.Arrange(new Rect(0, 0, 816, 1056));
            var builder = new PdfDocumentBuilder(new PdfBuildOptions());
            builder.AddPage(canvas, new Size(816, 1056));
            var doc = new PdfDocument(builder.ToBytes(), null, new PdfServices { Proofing = proofing, Settings = () => settings, SaveSettings = _ => { } });
            _ = doc.View;
            IAssistantTarget target = doc;
            Assert.Contains("Informe de ventas", target.GetDocumentText(5000));
            Assert.False(target.CanReplaceSelection);
            var segments = target.GetTranslationSegments(false);
            Assert.Equal("Informe de ventas", Assert.Single(segments));
            target.ApplyTranslation(new[] { "Sales report" }, false);
            Assert.Contains("Sales report", doc.Pdfium.GetPageText(0));
            ((IPdfAssistantTarget)doc).AddNote("Asistente de IA", "Resumen del documento");
            Assert.Contains(Pdf.Engine.Pdfium.PdfiumEditing.ListAnnotations(doc.Pdfium, 0), a => a.Contents == "Resumen del documento");
            Assert.True(doc.Undo.Undo());
            Assert.True(doc.Undo.Undo());
            Assert.Contains("Informe de ventas", doc.Pdfium.GetPageText(0));
            doc.Dispose();
        });
    }
}
