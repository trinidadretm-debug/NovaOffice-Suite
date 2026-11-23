using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using NovaOffice.Core.Data;
using NovaOffice.Proofing;
using NovaOffice.Writer.Editing;
using NovaOffice.Writer.Model;

namespace NovaOffice.Writer.Tests;

/// <summary>Simula la escritura tecla a tecla en un RichTextBox real con autocorrección y control de cambios.</summary>
public class TypingTests
{
    private sealed class Harness
    {
        public Harness(bool trackChanges = false)
        {
            Model = WriterDocumentModel.CreateBlank();
            Model.TrackChanges = trackChanges;
            Rtb = new RichTextBox { Document = Model.Document };
            var folder = Path.Combine(Path.GetTempPath(), "NovaTyping", Guid.NewGuid().ToString("N"));
            var db = new NovaDatabase(new Core.Storage.AppPaths(folder).DatabaseFile);
            Proofing = new ProofingService(ProofingFixture.DictionariesFolder, new DictionaryStore(db), new AppSettings());
            Proofing.WhenReady.Wait();
            Editor = new EditorController(Rtb, Model, () => "Prueba");
            var adorner = new AnnotationAdorner(Rtb);
            Controller = new ProofingController(Rtb, Model, Proofing, adorner);
            Editor.TrackChanges.AttachInputHandlers();
            var first = (Paragraph)Model.Document.Blocks.FirstBlock;
            Rtb.Selection.Select(first.ContentStart, first.ContentStart);
        }

        public WriterDocumentModel Model { get; }
        public RichTextBox Rtb { get; }
        public ProofingService Proofing { get; }
        public EditorController Editor { get; }
        public ProofingController Controller { get; }

        public void Type(string text)
        {
            foreach (var c in text)
            {
                if (c == '\n')
                {
                    // Lo que hace Entrar en el RichTextBox (el comando necesita una ventana con foco).
                    var next = Rtb.CaretPosition.InsertParagraphBreak();
                    Rtb.Selection.Select(next, next);
                    continue;
                }
                if (c == ' ')
                {
                    // Igual que el control real: el espacio llega como tecla, no como texto.
                    var key = new KeyEventArgs(Keyboard.PrimaryDevice, new FakeSource(), 0, Key.Space) { RoutedEvent = Keyboard.PreviewKeyDownEvent };
                    Rtb.RaiseEvent(key);
                    if (!key.Handled)
                    {
                        Rtb.Selection.Text = " ";
                        Rtb.Selection.Select(Rtb.Selection.End, Rtb.Selection.End);
                    }
                    Pump();
                    continue;
                }
                var args = new TextCompositionEventArgs(Keyboard.PrimaryDevice, new TextComposition(InputManager.Current, Rtb, c.ToString()))
                {
                    RoutedEvent = TextCompositionManager.PreviewTextInputEvent,
                };
                Rtb.RaiseEvent(args);
                if (args.Handled) continue;
                // Inserción que haría el RichTextBox.
                Rtb.Selection.Text = c.ToString();
                Rtb.Selection.Select(Rtb.Selection.End, Rtb.Selection.End);
                Pump();
            }
            Pump();
        }

        /// <summary>Procesa la cola del hilo de la interfaz (como haría la aplicación entre teclas).</summary>
        private static void Pump() =>
            System.Windows.Threading.Dispatcher.CurrentDispatcher.Invoke(() => { }, System.Windows.Threading.DispatcherPriority.Background);

        public List<string> Paragraphs() =>
            WriterDocumentModel.AllParagraphs(Model.Document.Blocks).Select(WriterDocumentModel.PlainText).ToList();
    }

    [Fact]
    public void Autocorreccion_al_escribir()
    {
        Sta.Run(() =>
        {
            var h = new Harness();
            h.Type("informe de reparaciones\nayer el tecnico recomendo cambiar el inversor  porque estaba dañado. fui al taller.\n");
            var p = h.Paragraphs();
            Assert.Equal("Informe de reparaciones", p[0]);
            Assert.Equal("Ayer el técnico recomendó cambiar el inversor porque estaba dañado. Fui al taller.", p[1]);
        });
    }

    [Fact]
    public void Control_de_cambios_al_escribir_y_borrar()
    {
        Sta.Run(() =>
        {
            var h = new Harness();
            h.Type("Texto original");
            h.Model.TrackChanges = true;
            h.Type(" nuevo");
            // Borrar "original" con Supr desde su inicio.
            var p = (Paragraph)h.Model.Document.Blocks.FirstBlock;
            var map = ParagraphTextMap.Build(p);
            h.Rtb.Selection.Select(map.PointerAt(6), map.PointerAt(14));
            var key = new KeyEventArgs(Keyboard.PrimaryDevice, new FakeSource(), 0, Key.Delete) { RoutedEvent = Keyboard.PreviewKeyDownEvent };
            h.Rtb.RaiseEvent(key);
            Assert.True(key.Handled);

            var runs = WriterDocumentModel.AllInlines(h.Model.Document.Blocks).OfType<Run>().ToList();
            Assert.Contains(runs, r => r.Tag is TrackedChange { Kind: TrackedChangeKind.Insert } && r.Text == " nuevo");
            Assert.Contains(runs, r => r.Tag is TrackedChange { Kind: TrackedChangeKind.Delete } && r.Text == "original");
            Assert.Equal("Texto original nuevo", WriterDocumentModel.PlainText(p));

            Assert.Equal(2, h.Editor.TrackChanges.Accept(all: true));
            Assert.Equal("Texto  nuevo", WriterDocumentModel.PlainText(p));
            Assert.Empty(h.Editor.TrackChanges.AllChanges());
        });
    }

    [Fact]
    public void Buscar_reemplazar_y_estadisticas()
    {
        Sta.Run(() =>
        {
            var h = new Harness();
            h.Proofing.AutoCorrectOptions.Enabled = false;
            h.Type("El inversor falla. Revisar el inversor.\nOtro inversor aquí.");
            Assert.Equal(3, h.Editor.CountMatches("inversor", new FindOptions(false, true)));
            Assert.True(h.Editor.FindNext("revisar", new FindOptions(false, false)));
            Assert.Equal("Revisar", h.Rtb.Selection.Text);
            Assert.Equal(3, h.Editor.ReplaceAll("inversor", "regulador", new FindOptions(false, true)));
            Assert.Equal("El regulador falla. Revisar el regulador.", h.Paragraphs()[0]);
            var stats = h.Editor.Statistics();
            Assert.Equal(9, stats.Words);
            Assert.Equal(2, stats.Paragraphs);
        });
    }

    private sealed class FakeSource : System.Windows.PresentationSource
    {
        protected override System.Windows.Media.CompositionTarget? GetCompositionTargetCore() => null;
        public override System.Windows.Media.Visual? RootVisual { get; set; }
        public override bool IsDisposed => false;
    }
}
