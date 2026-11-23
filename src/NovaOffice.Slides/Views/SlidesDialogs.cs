using System.Data;
using System.Globalization;
using System.IO.Packaging;
using System.Printing;
using System.Security.Cryptography;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using System.Windows.Xps;
using System.Windows.Xps.Packaging;
using NovaOffice.Calc.Engine;
using NovaOffice.Proofing;
using NovaOffice.Slides.Engine;
using NovaOffice.Slides.Rendering;
using NovaOffice.Slides.ViewModels;
using NovaOffice.UI.Dialogs;
using SlideMedia = NovaOffice.Slides.Engine.MediaElement;
using WpfMedia = System.Windows.Controls.MediaElement;

namespace NovaOffice.Slides.Views;

internal static class DialogStyle
{
    public static void Apply(Window w, string title, double width)
    {
        w.Title = title;
        w.Width = width;
        w.SizeToContent = SizeToContent.Height;
        w.ResizeMode = ResizeMode.NoResize;
        w.WindowStartupLocation = WindowStartupLocation.CenterOwner;
        w.ShowInTaskbar = false;
        w.FontFamily = new FontFamily("Segoe UI");
        w.FontSize = 13;
        w.SetResourceReference(Control.BackgroundProperty, "Brush.Window");
        w.SetResourceReference(Control.ForegroundProperty, "Brush.Text");
    }

    public static Button Button(string text, Action action, bool isDefault = false, bool isCancel = false)
    {
        var b = new Button { Content = text, Padding = new Thickness(12, 5, 12, 5), Margin = new Thickness(0, 0, 8, 0), MinWidth = 90, IsDefault = isDefault, IsCancel = isCancel };
        b.Click += (_, _) => action();
        return b;
    }
}

/// <summary>Galería de iconos (glifos de Segoe Fluent Icons incluidos en Windows) para insertarlos como imagen.</summary>
public sealed class IconPickerWindow : Window
{
    public static readonly (string Glyph, string Name)[] Icons =
    {
        ("", "Casa"), ("", "Persona"), ("", "Grupo"), ("", "Contacto"), ("", "Correo"), ("", "Teléfono"),
        ("", "Calendario"), ("", "Reloj"), ("", "Ubicación"), ("", "Mundo"), ("", "Carrito"), ("", "Pago"),
        ("", "Banco"), ("", "Gráfico"), ("", "Tendencia"), ("", "Imagen"), ("", "Video"), ("", "Sonido"),
        ("", "Biblioteca"), ("", "Diccionario"), ("", "Graduación"), ("", "Idea"), ("", "Bombilla"), ("", "Favorito"),
        ("", "Corazón"), ("", "Me gusta"), ("", "Correcto"), ("", "Cancelar"), ("", "Advertencia"), ("", "Información"),
        ("", "Ayuda"), ("", "Seguridad"), ("", "Llave"), ("", "Configuración"), ("", "Herramientas"), ("", "Rayo"),
        ("", "Sol"), ("", "Luna"), ("", "Nube"), ("", "Hoja"), ("", "Coche"), ("", "Avión"),
        ("", "Autobús"), ("", "Edificio"), ("", "Fábrica"), ("", "Equipo"), ("", "Tableta"), ("", "Móvil"),
        ("", "Wifi"), ("", "Nube de datos"), ("", "Carpeta"), ("", "Documento"), ("", "Mensaje"), ("", "Chat"),
        ("", "Enviar"), ("", "Descargar"), ("", "Subir"), ("", "Adelante"), ("", "Atrás"), ("", "Cambiar"),
        ("", "Bandera"), ("", "Etiqueta"), ("", "Objetivo"), ("", "Informe"), ("", "Lista"), ("", "Seleccionar"),
        ("", "Paleta"), ("", "Pincel"), ("", "Música"), ("", "Juego"), ("", "Altavoz"), ("", "Medalla"),
    };

    private readonly WrapPanel _grid = new() { Margin = new Thickness(0, 8, 0, 8) };
    private readonly TextBox _search = new() { Padding = new Thickness(6, 4, 6, 4) };
    private readonly ComboBox _color;
    private (string Glyph, string Name, string Color)? _result;

    private IconPickerWindow(SlideTheme theme)
    {
        DialogStyle.Apply(this, "Insertar icono", 640);
        var colors = Enumerable.Range(1, 6).Select(i => ($"accent{i}", $"Énfasis {i}")).Concat(new[] { ("tx1", "Color del texto"), ("#FFFFFF", "Blanco"), ("#000000", "Negro") }).ToList();
        _color = DialogBuilder.Combo(colors, "accent1");
        var root = new StackPanel { Margin = new Thickness(18) };
        var top = new DockPanel();
        var colorPanel = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(12, 0, 0, 0) };
        colorPanel.Children.Add(new TextBlock { Text = "Color:", VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 0, 6, 0) });
        _color.Width = 150;
        colorPanel.Children.Add(_color);
        DockPanel.SetDock(colorPanel, Dock.Right);
        top.Children.Add(colorPanel);
        top.Children.Add(_search);
        root.Children.Add(new TextBlock { Text = "Buscar un icono:", Margin = new Thickness(0, 0, 0, 4) });
        root.Children.Add(top);
        root.Children.Add(new ScrollViewer { Content = _grid, Height = 330, VerticalScrollBarVisibility = ScrollBarVisibility.Auto });
        var buttons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right };
        buttons.Children.Add(DialogStyle.Button("Cancelar", Close, isCancel: true));
        root.Children.Add(buttons);
        Content = root;
        _search.TextChanged += (_, _) => Fill(theme);
        _color.SelectionChanged += (_, _) => Fill(theme);
        Loaded += (_, _) => _search.Focus();
        Fill(theme);
    }

    private void Fill(SlideTheme theme)
    {
        _grid.Children.Clear();
        var color = (string)(_color.SelectedValue ?? "accent1");
        var brush = SlideRenderer.Brush(theme, color);
        var filter = _search.Text.Trim();
        foreach (var (glyph, name) in Icons.Where(i => filter.Length == 0 || CultureInfo.CurrentCulture.CompareInfo.IndexOf(i.Name, filter, CompareOptions.IgnoreCase | CompareOptions.IgnoreNonSpace) >= 0))
        {
            var panel = new StackPanel { Width = 84 };
            panel.Children.Add(new TextBlock { Text = glyph, FontFamily = new FontFamily("Segoe Fluent Icons, Segoe MDL2 Assets"), FontSize = 32, Foreground = brush, HorizontalAlignment = HorizontalAlignment.Center });
            panel.Children.Add(new TextBlock { Text = name, FontSize = 11, HorizontalAlignment = HorizontalAlignment.Center, TextTrimming = TextTrimming.CharacterEllipsis, Margin = new Thickness(0, 4, 0, 0) });
            var button = new Button { Content = panel, Margin = new Thickness(3), Padding = new Thickness(4, 8, 4, 6), Background = Brushes.Transparent, BorderThickness = new Thickness(1), ToolTip = name, Cursor = System.Windows.Input.Cursors.Hand };
            button.SetResourceReference(BorderBrushProperty, "Brush.Border");
            button.Click += (_, _) =>
            {
                _result = (glyph, name, color);
                DialogResult = true;
            };
            _grid.Children.Add(button);
        }
        if (_grid.Children.Count == 0) _grid.Children.Add(new TextBlock { Text = "No hay iconos con ese nombre.", Margin = new Thickness(8), Opacity = 0.7 });
    }

    public static (string Glyph, string Name, string Color)? Pick(Window? owner, SlideTheme theme)
    {
        var w = new IconPickerWindow(theme) { Owner = owner };
        return w.ShowDialog() == true ? w._result : null;
    }
}

/// <summary>Editor de los datos de un gráfico: tipo, título, leyenda y tabla de categorías × series.</summary>
public sealed class ChartDataWindow : Window
{
    private readonly DataTable _table = new();
    private readonly DataGrid _grid;
    private readonly TextBox _title;
    private readonly ComboBox _kind;
    private readonly CheckBox _legend;

    private ChartDataWindow(ChartElement chart)
    {
        DialogStyle.Apply(this, "Datos del gráfico", 640);
        _table.Columns.Add("Categoría", typeof(string));
        foreach (var s in chart.Series) _table.Columns.Add(UniqueColumn(s.Name), typeof(string));
        for (var r = 0; r < chart.Categories.Count; r++)
        {
            var row = _table.NewRow();
            row[0] = chart.Categories[r];
            for (var c = 0; c < chart.Series.Count; c++)
                row[c + 1] = r < chart.Series[c].Values.Count && chart.Series[c].Values[r] is double v ? v.ToString("0.##", CultureInfo.CurrentCulture) : "";
            _table.Rows.Add(row);
        }

        var root = new StackPanel { Margin = new Thickness(18) };
        var b = new Grid();
        b.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        b.ColumnDefinitions.Add(new ColumnDefinition());
        b.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        b.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(170) });
        _title = new TextBox { Text = chart.Title, Padding = new Thickness(4, 3, 4, 3), Margin = new Thickness(6, 0, 16, 0) };
        _kind = DialogBuilder.Combo(new[]
        {
            (ChartKind.Column, "Columnas"), (ChartKind.Bar, "Barras"), (ChartKind.Line, "Líneas"),
            (ChartKind.Pie, "Circular"), (ChartKind.Area, "Área"), (ChartKind.Scatter, "Dispersión"),
        }, chart.Kind);
        _kind.Margin = new Thickness(6, 0, 0, 0);
        var l1 = new TextBlock { Text = "Título:", VerticalAlignment = VerticalAlignment.Center };
        var l2 = new TextBlock { Text = "Tipo:", VerticalAlignment = VerticalAlignment.Center };
        Grid.SetColumn(_title, 1);
        Grid.SetColumn(l2, 2);
        Grid.SetColumn(_kind, 3);
        b.Children.Add(l1);
        b.Children.Add(_title);
        b.Children.Add(l2);
        b.Children.Add(_kind);
        root.Children.Add(b);
        _legend = new CheckBox { Content = "Mostrar leyenda", IsChecked = chart.ShowLegend, Margin = new Thickness(0, 10, 0, 6) };
        root.Children.Add(_legend);
        root.Children.Add(new TextBlock { Text = "Escriba los datos (la primera columna son las categorías; cada columna siguiente es una serie). Cambie el nombre de una serie haciendo doble clic en su encabezado.", TextWrapping = TextWrapping.Wrap, Opacity = 0.75, FontSize = 12, Margin = new Thickness(0, 0, 0, 6) });
        _grid = new DataGrid
        {
            ItemsSource = _table.DefaultView,
            Height = 260,
            CanUserAddRows = true,
            CanUserDeleteRows = true,
            AutoGenerateColumns = true,
            HeadersVisibility = DataGridHeadersVisibility.Column,
            CanUserSortColumns = false,
        };
        _grid.AutoGeneratingColumn += (_, e) => e.Column.Width = new DataGridLength(1, DataGridLengthUnitType.Star);
        _grid.MouseDoubleClick += (_, e) =>
        {
            if (e.OriginalSource is FrameworkElement fe && FindHeader(fe) is { } header && header.Column is { } column && column.DisplayIndex > 0)
            {
                var name = DialogBuilder.Prompt(this, "Nombre de la serie", "Nombre:", (string)column.Header);
                if (string.IsNullOrWhiteSpace(name)) return;
                _table.Columns[column.DisplayIndex].ColumnName = UniqueColumn(name.Trim());
                Rebind();
            }
        };
        root.Children.Add(_grid);
        var tools = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 8, 0, 0) };
        tools.Children.Add(DialogStyle.Button("Agregar serie", () =>
        {
            CommitGrid();
            _table.Columns.Add(UniqueColumn($"Serie {_table.Columns.Count}"), typeof(string));
            Rebind();
        }));
        tools.Children.Add(DialogStyle.Button("Quitar última serie", () =>
        {
            CommitGrid();
            if (_table.Columns.Count > 2) _table.Columns.RemoveAt(_table.Columns.Count - 1);
            Rebind();
        }));
        root.Children.Add(tools);
        var buttons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 14, 0, 0) };
        buttons.Children.Add(DialogStyle.Button("Aceptar", () => { CommitGrid(); DialogResult = true; }, isDefault: true));
        buttons.Children.Add(DialogStyle.Button("Cancelar", Close, isCancel: true));
        root.Children.Add(buttons);
        Content = root;
    }

    private static System.Windows.Controls.Primitives.DataGridColumnHeader? FindHeader(DependencyObject? d)
    {
        while (d is not null && d is not System.Windows.Controls.Primitives.DataGridColumnHeader) d = VisualTreeHelper.GetParent(d);
        return d as System.Windows.Controls.Primitives.DataGridColumnHeader;
    }

    private string UniqueColumn(string name)
    {
        if (name.Length == 0) name = "Serie";
        var candidate = name;
        for (var i = 2; _table.Columns.Contains(candidate); i++) candidate = $"{name} ({i})";
        return candidate;
    }

    private void CommitGrid()
    {
        _grid.CommitEdit(DataGridEditingUnit.Cell, true);
        _grid.CommitEdit(DataGridEditingUnit.Row, true);
    }

    private void Rebind()
    {
        _grid.ItemsSource = null;
        _grid.ItemsSource = _table.DefaultView;
    }

    private ChartElement Result()
    {
        var chart = new ChartElement
        {
            Kind = (ChartKind)_kind.SelectedValue,
            Title = _title.Text.Trim(),
            ShowLegend = _legend.IsChecked == true,
        };
        var rows = _table.Rows.Cast<DataRow>().Where(r => r.RowState != DataRowState.Deleted && r.ItemArray.Any(v => v is string s && s.Length > 0)).ToList();
        chart.Categories = rows.Select((r, i) => r[0] is string s && s.Length > 0 ? s : (i + 1).ToString(CultureInfo.InvariantCulture)).ToList();
        for (var c = 1; c < _table.Columns.Count; c++)
        {
            chart.Series.Add(new ChartSeriesData
            {
                Name = _table.Columns[c].ColumnName,
                Values = rows.Select(r => r[c] is string s && double.TryParse(s, NumberStyles.Float, CultureInfo.CurrentCulture, out var v) ? v
                    : r[c] is string t && double.TryParse(t.Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out var w) ? w : (double?)null).ToList(),
            });
        }
        return chart;
    }

    public static ChartElement? Edit(Window? owner, ChartElement chart)
    {
        var w = new ChartDataWindow(chart) { Owner = owner };
        return w.ShowDialog() == true ? w.Result() : null;
    }
}

/// <summary>Reproduce un video o audio de la diapositiva desde el editor.</summary>
public sealed class MediaPreviewWindow : Window
{
    private MediaPreviewWindow(SlideMedia media, string file)
    {
        Title = media.FileName;
        Width = media.Kind == MediaKind.Video ? 800 : 420;
        Height = media.Kind == MediaKind.Video ? 500 : 160;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        Background = Brushes.Black;
        var player = new WpfMedia { Source = new Uri(file), LoadedBehavior = MediaState.Manual, UnloadedBehavior = MediaState.Close };
        var grid = new Grid();
        grid.Children.Add(player);
        if (media.Kind == MediaKind.Audio)
            grid.Children.Add(new TextBlock { Text = "  " + media.FileName, Foreground = Brushes.White, FontSize = 16, FontFamily = new FontFamily("Segoe UI, Segoe Fluent Icons"), HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center });
        Content = grid;
        Loaded += (_, _) => player.Play();
        Closed += (_, _) =>
        {
            player.Close();
            try { File.Delete(file); }
            catch (IOException) { }
        };
    }

    public static void Show(Window? owner, SlideMedia media)
    {
        var folder = Path.Combine(Path.GetTempPath(), "NovaOffice", "preview");
        Directory.CreateDirectory(folder);
        var file = Path.Combine(folder, Convert.ToHexString(SHA1.HashData(media.Data))[..16] + media.Extension);
        File.WriteAllBytes(file, media.Data);
        new MediaPreviewWindow(media, file) { Owner = owner }.Show();
    }
}

/// <summary>Revisión ortográfica de todos los textos de la presentación (también las notas).</summary>
public sealed class SlidesSpellWindow : Window
{
    private sealed record Issue(int Slide, SlideElement? Element, TextParagraph? Paragraph, WordToken Word);

    private readonly SlidesViewModel _vm;
    private readonly ProofingService _proofing;
    private readonly List<Issue> _issues = new();
    private readonly TextBlock _context = new() { TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 8), FontSize = 14 };
    private readonly ListBox _suggestions = new() { Height = 140 };
    private int _index;

    public SlidesSpellWindow(SlidesViewModel vm)
    {
        _vm = vm;
        _proofing = vm.Proofing;
        DialogStyle.Apply(this, "Ortografía", 480);
        var p = vm.Presentation;
        for (var s = 0; s < p.Slides.Count; s++)
        {
            foreach (var e in p.Slides[s].AllElements())
            foreach (var body in Bodies(e))
            foreach (var para in body.Paragraphs)
            foreach (var w in TextTokenizer.Words(para.PlainText))
                if (!_proofing.IsWordCorrect(w.Text)) _issues.Add(new Issue(s, e, para, w));
        }

        var root = new StackPanel { Margin = new Thickness(18) };
        root.Children.Add(_context);
        root.Children.Add(new TextBlock { Text = "Sugerencias:", Margin = new Thickness(0, 0, 0, 4) });
        root.Children.Add(_suggestions);
        var buttons = new WrapPanel { Margin = new Thickness(0, 12, 0, 0) };
        buttons.Children.Add(DialogStyle.Button("Cambiar", Change));
        buttons.Children.Add(DialogStyle.Button("Omitir", () => Show(_index + 1)));
        buttons.Children.Add(DialogStyle.Button("Omitir todo", () => { _proofing.IgnoreAll(_issues[_index].Word.Text); Show(_index + 1); }));
        buttons.Children.Add(DialogStyle.Button("Agregar al diccionario", () => { _proofing.AddToDictionary(_issues[_index].Word.Text); Show(_index + 1); }));
        buttons.Children.Add(DialogStyle.Button("Cerrar", Close, isCancel: true));
        foreach (var b in buttons.Children.OfType<Button>()) b.Margin = new Thickness(0, 0, 6, 6);
        root.Children.Add(buttons);
        Content = root;
        _suggestions.MouseDoubleClick += (_, _) => Change();
        Loaded += (_, _) => Show(0);
    }

    private static IEnumerable<TextBody> Bodies(SlideElement e) => e switch
    {
        ShapeElement { IsLine: false } s => new[] { s.Text },
        TableElement t => t.Rows.SelectMany(r => r).Select(c => c.Text),
        _ => Array.Empty<TextBody>(),
    };

    private void Show(int index)
    {
        while (index < _issues.Count && _proofing.IsWordCorrect(_issues[index].Word.Text)) index++;
        _index = index;
        if (_index >= _issues.Count)
        {
            DialogBuilder.Info(this, _issues.Count == 0 ? "No se encontraron errores ortográficos." : "La revisión ortográfica ha finalizado.", "Ortografía");
            Close();
            return;
        }
        var issue = _issues[_index];
        _vm.GoToCommand.Execute(issue.Slide);
        if (issue.Element is not null && _vm.CurrentSlide.Elements.FirstOrDefault(e => e.Id == issue.Element.Id) is { } top) _vm.Canvas.Select(new[] { top });
        _context.Text = $"Diapositiva {issue.Slide + 1}: «{issue.Word.Text}» no está en el diccionario.";
        _suggestions.ItemsSource = _proofing.Suggest(issue.Word.Text);
        _suggestions.SelectedIndex = _suggestions.Items.Count > 0 ? 0 : -1;
    }

    private void Change()
    {
        if (_index >= _issues.Count) return;
        if (_suggestions.SelectedItem is not string replacement) { Show(_index + 1); return; }
        var issue = _issues[_index];
        if (issue.Paragraph is { } paragraph && issue.Word.Start + issue.Word.Length <= paragraph.PlainText.Length)
        {
            _vm.Commit("Corregir ortografía", () => Replace(paragraph, issue.Word.Start, issue.Word.Length, replacement));
            var delta = replacement.Length - issue.Word.Length;
            for (var i = _index + 1; i < _issues.Count && ReferenceEquals(_issues[i].Paragraph, paragraph); i++)
                _issues[i] = _issues[i] with { Word = _issues[i].Word with { Start = _issues[i].Word.Start + delta } };
            _vm.Canvas.Refresh();
            _vm.QueueThumb(_vm.CurrentIndex);
        }
        Show(_index + 1);
    }

    /// <summary>Reemplaza un tramo del texto del párrafo conservando el formato del fragmento donde empieza.</summary>
    internal static void Replace(TextParagraph p, int start, int length, string replacement)
    {
        var offset = 0;
        var pending = replacement;
        foreach (var run in p.Runs)
        {
            var len = run.Text.Length;
            if (length > 0 && start < offset + len)
            {
                var local = Math.Max(0, start - offset);
                var take = Math.Min(length, len - local);
                run.Text = run.Text[..local] + pending + run.Text[(local + take)..];
                pending = "";
                length -= take;
                start = offset + len;
            }
            offset += len;
        }
    }
}

public enum SlidePrintLayout { Slides, Notes, Handouts }

/// <summary>Impresión y vista previa: diapositivas, páginas de notas o documentos (6 por página).</summary>
public static class SlidePrinter
{
    private sealed class Paginator : DocumentPaginator
    {
        private readonly Presentation _presentation;
        private readonly SlidePrintLayout _layout;
        private readonly string _title;
        private readonly List<int> _slides;

        public Paginator(Presentation presentation, SlidePrintLayout layout, string title)
        {
            _presentation = presentation;
            _layout = layout;
            _title = title;
            _slides = Enumerable.Range(0, presentation.Slides.Count).ToList();
            PageSize = layout == SlidePrintLayout.Slides ? new Size(11 * 96, 8.5 * 96) : new Size(8.5 * 96, 11 * 96);
        }

        public override bool IsPageCountValid => true;
        public override int PageCount => _layout == SlidePrintLayout.Handouts ? (_slides.Count + 5) / 6 : _slides.Count;
        public override Size PageSize { get; set; }
        public override IDocumentPaginatorSource? Source => null;

        public override DocumentPage GetPage(int pageNumber)
        {
            var visual = new DrawingVisual();
            const double margin = 48;
            using (var dc = visual.RenderOpen())
            {
                dc.DrawRectangle(Brushes.White, null, new Rect(PageSize));
                var ppd = 1.0;
                var area = new Rect(margin, margin, PageSize.Width - 2 * margin, PageSize.Height - 2 * margin);
                switch (_layout)
                {
                    case SlidePrintLayout.Slides:
                        DrawSlide(dc, _slides[pageNumber], Fit(area));
                        break;
                    case SlidePrintLayout.Notes:
                    {
                        var top = new Rect(area.X, area.Y, area.Width, area.Height * 0.45);
                        DrawSlide(dc, _slides[pageNumber], Fit(top));
                        var notes = _presentation.Slides[_slides[pageNumber]].Notes;
                        var text = new FormattedText(notes.Length > 0 ? notes : "", CultureInfo.GetCultureInfo("es-DO"), FlowDirection.LeftToRight, new Typeface("Segoe UI"), 14, Brushes.Black, ppd)
                        {
                            MaxTextWidth = area.Width,
                            MaxTextHeight = area.Height * 0.5,
                            Trimming = TextTrimming.WordEllipsis,
                        };
                        dc.DrawText(text, new Point(area.X, top.Bottom + 24));
                        break;
                    }
                    case SlidePrintLayout.Handouts:
                    {
                        var cellW = area.Width / 2;
                        var cellH = (area.Height - 20) / 3;
                        for (var i = 0; i < 6; i++)
                        {
                            var index = pageNumber * 6 + i;
                            if (index >= _slides.Count) break;
                            var cell = new Rect(area.X + i % 2 * cellW + 8, area.Y + 20 + i / 2 * cellH + 8, cellW - 16, cellH - 16);
                            DrawSlide(dc, _slides[index], Fit(cell));
                        }
                        var header = new FormattedText(_title, CultureInfo.GetCultureInfo("es-DO"), FlowDirection.LeftToRight, new Typeface("Segoe UI"), 11, Brushes.Gray, ppd);
                        dc.DrawText(header, new Point(area.X, area.Y - 8));
                        break;
                    }
                }
                var footer = new FormattedText($"{pageNumber + 1}", CultureInfo.InvariantCulture, FlowDirection.LeftToRight, new Typeface("Segoe UI"), 10, Brushes.Gray, ppd);
                dc.DrawText(footer, new Point(PageSize.Width - margin - footer.Width, PageSize.Height - margin / 2 - footer.Height));
            }
            return new DocumentPage(visual, PageSize, new Rect(PageSize), new Rect(PageSize));
        }

        private Rect Fit(Rect area)
        {
            var ratio = _presentation.SlideWidth / _presentation.SlideHeight;
            var w = Math.Min(area.Width, area.Height * ratio);
            var h = w / ratio;
            return new Rect(area.X + (area.Width - w) / 2, area.Y + (area.Height - h) / 2, w, h);
        }

        private void DrawSlide(DrawingContext dc, int index, Rect target)
        {
            var image = SlideImages.Render(_presentation.Slides[index], _presentation, (int)Math.Min(2400, target.Width * 2));
            dc.DrawImage(image, target);
            dc.DrawRectangle(null, new Pen(Brushes.Gray, 0.75), target);
        }
    }

    public static void Print(Window? owner, Presentation presentation, string title, SlidePrintLayout layout)
    {
        var dialog = new PrintDialog { UserPageRangeEnabled = false };
        if (layout == SlidePrintLayout.Slides) dialog.PrintTicket.PageOrientation = PageOrientation.Landscape;
        if (dialog.ShowDialog() != true) return;
        try
        {
            dialog.PrintDocument(new Paginator(presentation, layout, title), title);
        }
        catch (PrintingCanceledException)
        {
            // El usuario canceló en la cola de impresión.
        }
        catch (PrintQueueException ex)
        {
            DialogBuilder.Error(owner, "No se pudo imprimir.\n\n" + ex.Message, "NovaSlides");
        }
    }

    public static void Preview(Window? owner, Presentation presentation, string title, SlidePrintLayout layout)
    {
        var file = Path.Combine(Path.GetTempPath(), "NovaOffice", $"vista-previa-{Guid.NewGuid():N}.xps");
        Directory.CreateDirectory(Path.GetDirectoryName(file)!);
        var xps = new XpsDocument(file, FileAccess.ReadWrite);
        XpsDocument.CreateXpsDocumentWriter(xps).Write(new Paginator(presentation, layout, title));
        var window = new Window
        {
            Title = $"Vista previa — {title}",
            Owner = owner,
            Width = 900,
            Height = 760,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Content = new DocumentViewer { Document = xps.GetFixedDocumentSequence() },
        };
        window.Closed += (_, _) =>
        {
            xps.Close();
            try { File.Delete(file); }
            catch (IOException) { }
        };
        window.Show();
    }
}
