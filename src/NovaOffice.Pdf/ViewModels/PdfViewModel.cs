using System.Collections.ObjectModel;
using System.Diagnostics;
using System.Security.Cryptography.X509Certificates;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Microsoft.Win32;
using NovaOffice.Core.Storage;
using NovaOffice.Pdf.Conversion;
using NovaOffice.Pdf.Engine.Editing;
using NovaOffice.Pdf.Engine.Pdfium;
using NovaOffice.Pdf.Engine.Writing;
using NovaOffice.Pdf.Views;
using NovaOffice.UI.Dialogs;

namespace NovaOffice.Pdf.ViewModels;

public sealed partial class PdfThumb : ObservableObject
{
    public PdfThumb(int index) => Index = index;
    public int Index { get; }
    public string Label => (Index + 1).ToString();
    [ObservableProperty] private ImageSource? _image;
    [ObservableProperty] private double _width = 120;
    [ObservableProperty] private double _height = 155;
}

public sealed class BookmarkItem
{
    public required string Title { get; init; }
    public required int PageIndex { get; init; }
    public double? Top { get; init; }
    public required IReadOnlyList<int> Path { get; init; }
    public List<BookmarkItem> Children { get; } = new();
}

public sealed record CommentItem(int PageIndex, int Index, string Kind, string Author, string Text, Rect Bounds)
{
    public string Header => $"{Kind} · pág. {PageIndex + 1}" + (Author.Length > 0 ? " · " + Author : "");
}

public sealed record ColorChoice(string Name, Color Color)
{
    public Brush Brush => new SolidColorBrush(Color);
}

public sealed partial class PdfViewModel : ObservableObject, IPdfViewerHost
{
    private readonly PdfDocument _document;
    private int _thumbVersion;

    public PdfViewModel(PdfDocument document, PdfViewer viewer)
    {
        _document = document;
        Viewer = viewer;
        Viewer.Host = this;
        Viewer.AutoCorrect = document.Services.Proofing.AutoCorrect;
        Viewer.ToolChanged += (_, _) => OnPropertyChanged(nameof(Tool));
        Viewer.ZoomChanged += (_, _) => OnPropertyChanged(nameof(ZoomText));
        Viewer.SelectionChanged += (_, _) => OnPropertyChanged(nameof(HasTextSelection));
        document.ContentChanged += (_, _) => Reload();
        Signature = LoadSavedSignature();
        Reload();
    }

    public PdfViewer Viewer { get; }
    private Window? Owner => _document.Owner;
    private PdfiumDocument Doc => _document.Pdfium;
    private string Author => _document.Services.Settings().UserName;

    public ObservableCollection<PdfThumb> Thumbs { get; } = new();
    public ObservableCollection<BookmarkItem> Bookmarks { get; } = new();
    public ObservableCollection<CommentItem> Comments { get; } = new();
    public ObservableCollection<PdfSearchHit> SearchResults { get; } = new();
    public List<PdfFormField> Fields { get; private set; } = new();
    private readonly List<(int Page, Rect Rect)> _redactions = new();

    public static IReadOnlyList<ColorChoice> InkColors { get; } = new[]
    {
        new ColorChoice("Azul", Color.FromRgb(0x1A, 0x5F, 0xB4)), new ColorChoice("Rojo", Color.FromRgb(0xC4, 0x1E, 0x3A)),
        new ColorChoice("Verde", Color.FromRgb(0x1E, 0x8E, 0x3E)), new ColorChoice("Negro", Colors.Black),
        new ColorChoice("Naranja", Color.FromRgb(0xE8, 0x6A, 0x10)), new ColorChoice("Morado", Color.FromRgb(0x7B, 0x3F, 0xB5)),
    };

    public static IReadOnlyList<ColorChoice> HighlightColors { get; } = new[]
    {
        new ColorChoice("Amarillo", Color.FromRgb(0xFF, 0xE5, 0x00)), new ColorChoice("Verde", Color.FromRgb(0x7F, 0xE0, 0x7F)),
        new ColorChoice("Celeste", Color.FromRgb(0x7F, 0xD4, 0xFF)), new ColorChoice("Rosa", Color.FromRgb(0xFF, 0x8F, 0xC8)),
        new ColorChoice("Naranja", Color.FromRgb(0xFF, 0xB0, 0x50)),
    };

    public static IReadOnlyList<(double Value, string Label)> InkWidths { get; } = new[] { (1.0, "Fino (1 pt)"), (2.0, "Normal (2 pt)"), (4.0, "Grueso (4 pt)") };

    private bool _patternWarningShown;

    /// <summary>
    /// Antes de reescribir el contenido de páginas (editar texto, marcas de agua…): si usan degradados
    /// creados por otro programa, se avisa de que podrían perderse.
    /// </summary>
    private bool ConfirmRewrite(IEnumerable<int> pages)
    {
        if (_patternWarningShown) return true;
        var affected = PdfDocumentOps.PagesWithPatterns(_document.Bytes, pages);
        if (affected.Count == 0) return true;
        if (!DialogBuilder.Confirm(Owner, $"La página {affected[0] + 1}{(affected.Count > 1 ? " (y otras)" : "")} tiene rellenos con degradado creados por otro programa. Al modificar el contenido de la página, esos degradados pueden verse como color sólido.\n\n¿Desea continuar?", "NovaPDF"))
            return false;
        _patternWarningShown = true;
        return true;
    }

    private IEnumerable<int> AllPages => Enumerable.Range(0, PageCount);

    public static IReadOnlyList<string> StandardFonts { get; } = new[] { "Helvetica", "Helvetica-Bold", "Times-Roman", "Times-Bold", "Times-Italic", "Courier" };
    public static IReadOnlyList<double> FontSizes { get; } = new double[] { 8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72 };
    public static IReadOnlyList<(string Label, Color Color)> Stamps => StampLabels.All;

    [ObservableProperty] private ColorChoice _inkColor = InkColors[0];
    [ObservableProperty] private ColorChoice _highlightColor = HighlightColors[0];
    [ObservableProperty] private double _inkWidth = 2;
    [ObservableProperty] private string _textFont = "Helvetica";
    [ObservableProperty] private double _textSize = 12;
    [ObservableProperty] private ColorChoice _textColor = new("Negro", Colors.Black);
    [ObservableProperty] private string _stampLabel = "APROBADO";
    [ObservableProperty] private byte[]? _signature;
    [ObservableProperty] private string _searchText = "";
    [ObservableProperty] private bool _matchCase;
    [ObservableProperty] private string _searchStatus = "";
    [ObservableProperty] private int _currentPage;
    [ObservableProperty] private int _selectedThumbIndex = -1;

    partial void OnInkColorChanged(ColorChoice value) => Viewer.InkColor = value.Color;
    partial void OnInkWidthChanged(double value) => Viewer.InkWidth = value;

    public PdfTool Tool
    {
        get => Viewer.Tool;
        set => Viewer.Tool = value;
    }

    public bool HasTextSelection => Viewer.SelectedText.Length > 0;
    public bool FillForms
    {
        get => Viewer.FillForms;
        set
        {
            Viewer.FillForms = value;
            Viewer.RefreshOverlay();
            OnPropertyChanged();
        }
    }

    public int PageCount => Doc.PageCount;
    public string PageStatus => $"Página {CurrentPage + 1} de {PageCount}";
    public string ZoomText => $"{Math.Round(Viewer.Zoom * 100)} %";
    public string SecurityStatus =>
        _document.IsReadOnly ? "Sólo lectura (protegido)" :
        _document.HasSignatures ? "Firmado digitalmente" :
        _document.Protection is not null ? "Protegido con contraseña" : "";
    public int PendingRedactionCount => _redactions.Count;

    // ───────────────────────────── Recarga tras cada cambio ─────────────────────────────

    private void Reload()
    {
        Viewer.SetDocument(Doc);
        try
        {
            Fields = PdfForms.Read(_document.Bytes, Doc).ToList();
        }
        catch (InvalidDataException)
        {
            Fields = new List<PdfFormField>();
        }
        Viewer.Fields = Fields;
        _redactions.RemoveAll(r => r.Page >= Doc.PageCount);
        Viewer.PendingRedactions = _redactions;
        if (SearchResults.Count > 0) RunSearch(keepIndex: true);
        LoadBookmarks();
        LoadComments();
        LoadThumbs();
        Viewer.RefreshOverlay();
        OnPropertyChanged(nameof(PageCount));
        OnPropertyChanged(nameof(PageStatus));
        OnPropertyChanged(nameof(SecurityStatus));
        OnPropertyChanged(nameof(PendingRedactionCount));
    }

    private void LoadThumbs()
    {
        var version = ++_thumbVersion;
        var doc = Doc;
        var sizes = doc.GetPageSizes();
        // Se reutilizan las miniaturas existentes (conservan su imagen hasta que llega la nueva): tras
        // cada edición no se vacía el panel ni parpadea. Sólo sobran o faltan las de páginas quitadas o añadidas.
        while (Thumbs.Count > sizes.Count) Thumbs.RemoveAt(Thumbs.Count - 1);
        for (var i = 0; i < sizes.Count; i++)
        {
            var scale = Math.Min(120 / sizes[i].Width, 160 / sizes[i].Height);
            if (i < Thumbs.Count)
            {
                Thumbs[i].Width = sizes[i].Width * scale;
                Thumbs[i].Height = sizes[i].Height * scale;
            }
            else Thumbs.Add(new PdfThumb(i) { Width = sizes[i].Width * scale, Height = sizes[i].Height * scale });
        }
        var context = (SynchronizationContext.Current is null ? TaskScheduler.Current : TaskScheduler.FromCurrentSynchronizationContext());
        Task.Run(async () =>
        {
            for (var i = 0; i < sizes.Count; i++)
            {
                if (version != _thumbVersion) return;
                BitmapSource image;
                try
                {
                    image = doc.Render(i, Math.Min(240 / sizes[i].Width, 320 / sizes[i].Height));
                }
                catch (Exception ex) when (ex is ObjectDisposedException or InvalidDataException)
                {
                    return;
                }
                var index = i;
                await Task.Factory.StartNew(() =>
                {
                    if (version == _thumbVersion && index < Thumbs.Count) Thumbs[index].Image = image;
                }, CancellationToken.None, TaskCreationOptions.None, context);
            }
        });
    }

    private void LoadBookmarks()
    {
        Bookmarks.Clear();
        void Add(IEnumerable<PdfBookmark> items, ICollection<BookmarkItem> target, List<int> path)
        {
            var i = 0;
            foreach (var b in items)
            {
                var itemPath = new List<int>(path) { i++ };
                var item = new BookmarkItem { Title = b.Title, PageIndex = b.PageIndex, Top = b.Top, Path = itemPath };
                target.Add(item);
                Add(b.Children, item.Children, itemPath);
            }
        }
        Add(Doc.GetBookmarks(), Bookmarks, new List<int>());
    }

    private static readonly Dictionary<string, string> KindNames = new()
    {
        ["Text"] = "Nota", ["Highlight"] = "Resaltado", ["Underline"] = "Subrayado", ["StrikeOut"] = "Tachado", ["Squiggly"] = "Ondulado",
        ["Ink"] = "Dibujo", ["Square"] = "Rectángulo", ["Circle"] = "Elipse", ["Stamp"] = "Sello", ["FreeText"] = "Texto",
        ["Line"] = "Línea", ["Polygon"] = "Polígono", ["PolyLine"] = "Polilínea", ["FileAttachment"] = "Adjunto", ["Caret"] = "Inserción",
    };

    private void LoadComments()
    {
        Comments.Clear();
        for (var p = 0; p < Doc.PageCount; p++)
            foreach (var a in Viewer.Annotations(p))
                if (KindNames.TryGetValue(a.Subtype, out var kind))
                    Comments.Add(new CommentItem(p, a.Index, kind, a.Author, a.Contents, a.Bounds));
    }

    // ───────────────────────────── Herramientas y vista ─────────────────────────────

    [RelayCommand]
    private void SetTool(string? tool)
    {
        if (Enum.TryParse<PdfTool>(tool, out var t))
        {
            if (t == PdfTool.Signature && Signature is null && !CreateSignature()) return;
            Tool = t;
        }
    }

    [RelayCommand]
    private void Zoom(string? how)
    {
        switch (how)
        {
            case "in": Viewer.SetZoom(Viewer.Zoom * 1.2); break;
            case "out": Viewer.SetZoom(Viewer.Zoom / 1.2); break;
            case "width": Viewer.FitWidth(); break;
            case "page": Viewer.FitPage(); break;
            case "100": Viewer.SetZoom(1); break;
        }
    }

    [RelayCommand]
    private void GoToPage(object? page)
    {
        var index = page switch { int i => i, PdfThumb t => t.Index, string s when int.TryParse(s, out var n) => n - 1, _ => CurrentPage };
        Viewer.GoToPage(index);
    }

    [RelayCommand]
    private void GoToBookmark(BookmarkItem? item)
    {
        if (item is { PageIndex: >= 0 }) Viewer.GoToPage(item.PageIndex, item.Top);
    }

    [RelayCommand]
    private void GoToComment(CommentItem? item)
    {
        if (item is null) return;
        Viewer.GoToPage(item.PageIndex, Math.Max(0, item.Bounds.Top - 40));
    }

    [RelayCommand]
    private void CopyText()
    {
        if (Viewer.SelectedText.Length > 0) Clipboard.SetText(Viewer.SelectedText);
    }

    public void OnViewerPageChanged(int page)
    {
        CurrentPage = page;
        SelectedThumbIndex = page;
        OnPropertyChanged(nameof(PageStatus));
    }

    // ───────────────────────────── Búsqueda ─────────────────────────────

    [RelayCommand]
    private void Search(string? direction)
    {
        if (direction is "next" or "previous" && SearchResults.Count > 0)
        {
            var step = direction == "previous" ? -1 : 1;
            Viewer.CurrentHit = (Viewer.CurrentHit + step + SearchResults.Count) % SearchResults.Count;
            ShowHit();
            return;
        }
        RunSearch(keepIndex: false);
    }

    private void RunSearch(bool keepIndex)
    {
        SearchResults.Clear();
        if (SearchText.Trim().Length == 0)
        {
            Viewer.SearchHits = Array.Empty<PdfSearchHit>();
            SearchStatus = "";
            Viewer.RefreshOverlay();
            return;
        }
        foreach (var hit in Doc.Search(SearchText.Trim(), MatchCase, wholeWord: false)) SearchResults.Add(hit);
        Viewer.SearchHits = SearchResults.ToList();
        SearchStatus = SearchResults.Count == 0 ? "No se encontró" : $"{SearchResults.Count} resultado(s)";
        if (!keepIndex) Viewer.CurrentHit = SearchResults.Count > 0 ? Math.Max(0, SearchResults.ToList().FindIndex(h => h.PageIndex >= CurrentPage)) : -1;
        else Viewer.CurrentHit = Math.Min(Viewer.CurrentHit, SearchResults.Count - 1);
        if (!keepIndex) ShowHit();
        Viewer.RefreshOverlay();
    }

    [RelayCommand]
    private void ShowSearchHit(PdfSearchHit? hit)
    {
        if (hit is null) return;
        Viewer.CurrentHit = SearchResults.IndexOf(hit);
        ShowHit();
    }

    private void ShowHit()
    {
        if (Viewer.CurrentHit < 0 || Viewer.CurrentHit >= SearchResults.Count) return;
        var hit = SearchResults[Viewer.CurrentHit];
        if (hit.Rects.Count > 0) Viewer.ShowRect(hit.PageIndex, hit.Rects[0]);
        SearchStatus = $"{Viewer.CurrentHit + 1} de {SearchResults.Count}";
        Viewer.RefreshOverlay();
    }

    // ───────────────────────────── Acciones del visor ─────────────────────────────

    public void OnMarkup(int page, IReadOnlyList<Rect> lines, PdfTool tool, string text)
    {
        var kind = tool switch { PdfTool.Underline => MarkupKind.Underline, PdfTool.StrikeOut => MarkupKind.StrikeOut, _ => MarkupKind.Highlight };
        var color = kind == MarkupKind.Highlight ? HighlightColor.Color : kind == MarkupKind.StrikeOut ? Color.FromRgb(0xC4, 0x1E, 0x3A) : InkColor.Color;
        _document.ApplyPdfium(kind switch { MarkupKind.Underline => "Subrayar", MarkupKind.StrikeOut => "Tachar", _ => "Resaltar" },
            d => PdfAnnotator.AddTextMarkup(d, page, kind, lines, color, Author, ""));
    }

    /// <summary>Botones de la cinta: aplican el marcado a la selección de texto actual.</summary>
    [RelayCommand]
    private void Markup(string? kind)
    {
        var tool = kind switch { "underline" => PdfTool.Underline, "strike" => PdfTool.StrikeOut, _ => PdfTool.Highlight };
        if (Viewer.SelectionRects.Count > 0 && Viewer.SelectionPage >= 0)
        {
            OnMarkup(Viewer.SelectionPage, Viewer.SelectionRects, tool, Viewer.SelectedText);
            Viewer.ClearTextSelection();
        }
        else Tool = tool;
    }

    public void OnPointTool(int page, Point at, PdfTool tool)
    {
        switch (tool)
        {
            case PdfTool.Note:
                var text = DialogBuilder.Prompt(Owner, "Nota adhesiva", "Comentario:", "");
                if (string.IsNullOrWhiteSpace(text)) return;
                _document.ApplyPdfium("Nota", d => PdfAnnotator.AddNote(d, page, new Point(at.X - 10, at.Y - 10), text, Author, Color.FromRgb(0xFF, 0xD3, 0x3A)));
                break;
            case PdfTool.Stamp:
                var color = StampLabels.All.FirstOrDefault(s => s.Label == StampLabel).Color;
                _document.ApplyPdfium("Sello", d => PdfAnnotator.AddStamp(d, page, at, StampLabel, color == default ? Colors.DarkRed : color, Author));
                break;
            case PdfTool.Signature when Signature is { } png:
                var image = PdfiumEditing_Decode(png);
                var width = 160.0;
                var height = width * image.PixelHeight / Math.Max(1, image.PixelWidth);
                _document.ApplyPdfium("Firma", d => PdfAnnotator.AddImageStamp(d, page, new Rect(at.X - width / 2, at.Y - height / 2, width, height), png, Author, "Firma"));
                Tool = PdfTool.Select;
                break;
        }
    }

    private static BitmapSource PdfiumEditing_Decode(byte[] data)
    {
        var frame = BitmapDecoder.Create(new MemoryStream(data), BitmapCreateOptions.None, BitmapCacheOption.OnLoad).Frames[0];
        frame.Freeze();
        return frame;
    }

    public void OnRectTool(int page, Rect rect, PdfTool tool)
    {
        switch (tool)
        {
            case PdfTool.Rectangle or PdfTool.Ellipse:
                _document.ApplyPdfium(tool == PdfTool.Ellipse ? "Elipse" : "Rectángulo",
                    d => PdfAnnotator.AddShape(d, page, tool == PdfTool.Ellipse ? ShapeKind.Ellipse : ShapeKind.Rectangle, rect.TopLeft, rect.BottomRight, InkColor.Color, null, InkWidth, Author));
                break;
            case PdfTool.TextBox:
            {
                var text = DialogBuilder.Prompt(Owner, "Cuadro de texto", "Texto:", "");
                if (string.IsNullOrWhiteSpace(text)) return;
                _document.ApplyPdfium("Cuadro de texto", d => PdfAnnotator.AddTextBox(d, page, rect, text, TextSize, TextColor.Color, true, Author));
                break;
            }
            case PdfTool.AddImage:
            {
                var dialog = new OpenFileDialog { Filter = "Imágenes|*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.tif;*.tiff", Title = "Insertar imagen" };
                if (dialog.ShowDialog(Owner) != true) return;
                var data = File.ReadAllBytes(dialog.FileName);
                var image = PdfiumEditing_Decode(data);
                var fitted = rect;
                var ratio = image.PixelWidth / (double)Math.Max(1, image.PixelHeight);
                if (fitted.Width / fitted.Height > ratio) fitted.Width = fitted.Height * ratio;
                else fitted.Height = fitted.Width / ratio;
                if (!ConfirmRewrite(new[] { page })) return;
                _document.ApplyPdfium("Insertar imagen", d => PdfiumEditing.AddImage(d, page, fitted, data));
                Tool = PdfTool.EditObjects;
                break;
            }
            case PdfTool.Redact:
                _redactions.Add((page, rect));
                Viewer.PendingRedactions = _redactions;
                Viewer.RefreshOverlay();
                OnPropertyChanged(nameof(PendingRedactionCount));
                ApplyRedactionsCommand.NotifyCanExecuteChanged();
                break;
            case PdfTool.FieldText or PdfTool.FieldCheckBox or PdfTool.FieldCombo or PdfTool.FieldList or PdfTool.FieldButton:
                CreateField(page, rect, tool);
                break;
        }
    }

    public void OnInk(int page, IReadOnlyList<Point> stroke) =>
        _document.ApplyPdfium("Dibujo libre", d => PdfAnnotator.AddInk(d, page, new[] { stroke }, InkColor.Color, InkWidth, Author));

    public void OnLine(int page, Point from, Point to, PdfTool tool) =>
        _document.ApplyPdfium(tool == PdfTool.Arrow ? "Flecha" : "Línea",
            d => PdfAnnotator.AddShape(d, page, tool == PdfTool.Arrow ? ShapeKind.Arrow : ShapeKind.Line, from, to, InkColor.Color, null, InkWidth, Author));

    public void OnMoveAnnotation(int page, int index, Rect rect) =>
        _document.ApplyPdfium("Mover comentario", d => PdfiumEditing.MoveAnnotation(d, page, index, rect));

    public void OnDeleteAnnotation(int page, int index) =>
        _document.ApplyPdfium("Eliminar comentario", d => PdfiumEditing.RemoveAnnotation(d, page, index));

    public void OnMoveObject(int page, int index, Vector delta)
    {
        if (ConfirmRewrite(new[] { page })) _document.ApplyPdfium("Mover objeto", d => PdfiumEditing.MoveObject(d, page, index, delta));
    }

    public void OnResizeImage(int page, int index, Rect rect)
    {
        if (ConfirmRewrite(new[] { page })) _document.ApplyPdfium("Cambiar tamaño", d => PdfiumEditing.ResizeImage(d, page, index, rect));
    }

    public void OnDeleteObject(int page, int index)
    {
        if (ConfirmRewrite(new[] { page })) _document.ApplyPdfium("Eliminar objeto", d => PdfiumEditing.DeleteObject(d, page, index));
    }

    public void OnEditText(int page, PdfPageObject obj, string text)
    {
        if (!ConfirmRewrite(new[] { page })) return;
        TextEditResult? result = null;
        if (_document.ApplyPdfium("Editar texto", d => result = PdfiumEditing.EditText(d, page, obj.Index, text)) && result is { FontReplaced: true })
            DialogBuilder.Info(Owner, $"La fuente «{obj.FontName}» del PDF sólo incluye los caracteres que ya usaba, así que el texto nuevo se escribió con {result.FontUsed}, la fuente estándar más parecida.", "NovaPDF");
    }

    public void OnAddText(int page, Point baseline, string text)
    {
        if (ConfirmRewrite(new[] { page })) _document.ApplyPdfium("Añadir texto", d => PdfiumEditing.AddText(d, page, baseline, text, TextFont, TextSize, TextColor.Color));
    }

    public void OnFormValue(int page, int annotIndex, string value) =>
        _document.Apply("Rellenar campo", bytes => PdfForms.SetValues(bytes, new Dictionary<(int, int), string> { [(page, annotIndex)] = value }));

    public void OnLink(PdfLink link)
    {
        if (link.PageIndex is { } target && target >= 0) Viewer.GoToPage(target);
        else if (link.Uri is { } uri && Uri.TryCreate(uri, UriKind.Absolute, out var parsed) && parsed.Scheme is "http" or "https" or "mailto")
        {
            if (DialogBuilder.Confirm(Owner, $"¿Abrir este vínculo en el navegador?\n\n{uri}", "NovaPDF"))
                Process.Start(new ProcessStartInfo(parsed.AbsoluteUri) { UseShellExecute = true });
        }
    }

    [RelayCommand]
    private void DeleteSelected()
    {
        if (Viewer.SelectedAnnotation is { } a) OnDeleteAnnotation(a.Page, a.Index);
        else if (Viewer.SelectedObject is { } o) OnDeleteObject(o.Page, o.Index);
    }

    [RelayCommand]
    private void DeleteComment(CommentItem? item)
    {
        if (item is not null) OnDeleteAnnotation(item.PageIndex, item.Index);
    }

    // ───────────────────────────── Firmas ─────────────────────────────

    private static string SignaturePath => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NovaOffice", "firma.png");

    private static byte[]? LoadSavedSignature()
    {
        try
        {
            return File.Exists(SignaturePath) ? File.ReadAllBytes(SignaturePath) : null;
        }
        catch (IOException)
        {
            return null;
        }
    }

    [RelayCommand]
    private void NewSignature()
    {
        if (CreateSignature()) Tool = PdfTool.Signature;
    }

    private bool CreateSignature()
    {
        var png = SignatureDialog.Show(Owner, Author);
        if (png is null) return false;
        Signature = png;
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(SignaturePath)!);
            AtomicFileWriter.WriteAllBytesAsync(SignaturePath, png, CancellationToken.None).GetAwaiter().GetResult();
        }
        catch (IOException ex)
        {
            AppLog.Warn("No se pudo guardar la firma para otras sesiones", ex);
        }
        return true;
    }

    [RelayCommand]
    private async Task DigitalSign()
    {
        if (_document.IsDirty && DialogBuilder.Confirm(Owner, "La firma digital debe ser el último cambio del documento. ¿Desea firmar ahora la versión actual?", "NovaPDF") == false) return;
        if (_document.IsReadOnly || _document.Protection is { ReaderPasswordUnknown: true })
        {
            DialogBuilder.Info(Owner, _document.IsReadOnly
                ? "Este PDF está protegido contra modificaciones. Ábralo con la contraseña de propietario para firmarlo."
                : "Haga un cambio y guarde el PDF antes de firmarlo: hace falta su contraseña de lectura para volver a cifrarlo.", "NovaPDF");
            return;
        }
        var settings = _document.Services.Settings();
        var request = DigitalSignatureDialog.Show(Owner, Doc.PageCount, CurrentPage, settings.TimestampServer);
        if (request is null) return;
        if (request.TimestampServer != settings.TimestampServer)
        {
            var changed = settings.Clone();
            changed.TimestampServer = request.TimestampServer;
            _document.Services.SaveSettings(changed);
        }
        byte[] signed;
        byte[]? file = null;
        try
        {
            Mouse.Wait();
            signed = await PdfSecurity.SignAsync(_document.Bytes, request with { DisplayRect = request.Visible ? new Rect(Doc.GetPageSize(request.PageIndex).Width - 250, Doc.GetPageSize(request.PageIndex).Height - 110, 210, 64) : Rect.Empty }, _document.Protection);
            if (_document.Protection is { } protection)
            {
                // Firmado y cifrado a la vez: se guardará ese archivo exacto; en pantalla se usa su copia sin cifrar.
                file = signed;
                signed = PdfSecurity.RemoveProtection(file, protection.OwnerPassword);
            }
        }
        catch (Exception ex) when (ex is System.Security.Cryptography.CryptographicException or InvalidOperationException or InvalidDataException)
        {
            DialogBuilder.Error(Owner, "No se pudo firmar el documento.\n\n" + ex.Message, "NovaPDF");
            return;
        }
        finally
        {
            Mouse.Done();
            request.Certificate.Dispose();
        }
        if (!_document.Apply("Firma digital", _ => signed)) return;
        if (file is not null) _document.Seal(signed, file);
        DialogBuilder.Info(Owner, "Documento firmado. Guárdelo ahora: cualquier cambio posterior invalidará la firma.", "NovaPDF");
    }

    [RelayCommand]
    private void VerifySignatures()
    {
        var results = PdfSecurity.Verify(_document.BytesForVerification);
        if (results.Count == 0)
        {
            DialogBuilder.Info(Owner, "Este documento no tiene firmas digitales.", "NovaPDF");
            return;
        }
        var text = string.Join("\n\n", results.Select((r, i) =>
            $"Firma {i + 1}: {r.Signer}\n" +
            (r.SignedAt is { } at ? $"Fecha: {at:dd/MM/yyyy HH:mm}\n" : "") +
            (r.TimestampedAt is { } stamp ? $"Sello de tiempo: {stamp:dd/MM/yyyy HH:mm} ({r.TimestampAuthority})\n" : "") +
            (r.Reason.Length > 0 && _document.Protection is null ? $"Motivo: {r.Reason}\n" : "") +
            (r.IntegrityValid ? "✔ El contenido firmado no se ha modificado.\n" : "✘ " + r.Error + "\n") +
            (r.CoversWholeDocument ? "✔ Cubre todo el documento.\n" : "⚠ El documento tiene cambios añadidos después de firmar.\n") +
            (r.CertificateTrusted ? "✔ Certificado de confianza." : "⚠ El certificado no proviene de una autoridad de confianza en este equipo.") +
            (r.CertificateDetails.Length > 0 ? "\n" + r.CertificateDetails : "")));
        DialogBuilder.Info(Owner, text, "Firmas digitales");
    }

    // ───────────────────────────── Edición de páginas ─────────────────────────────

    private IReadOnlyList<int> SelectedPages() => new[] { Math.Clamp(SelectedThumbIndex >= 0 ? SelectedThumbIndex : CurrentPage, 0, Math.Max(0, PageCount - 1)) };

    [RelayCommand]
    private void RotatePages(string? direction)
    {
        var pages = SelectedPages();
        var turn = direction == "left" ? -1 : 1;
        _document.ApplyPdfium("Girar página", d =>
        {
            foreach (var p in pages) d.SetRotation(p, d.GetRotation(p) + turn);
        });
    }

    [RelayCommand]
    private void DeletePages()
    {
        if (PageCount <= 1)
        {
            DialogBuilder.Info(Owner, "Un PDF debe tener al menos una página.", "NovaPDF");
            return;
        }
        var pages = SelectedPages();
        _document.ApplyPdfium("Eliminar página", d =>
        {
            foreach (var p in pages.OrderByDescending(p => p)) d.DeletePage(p);
        });
    }

    [RelayCommand]
    private void InsertBlankPage()
    {
        var at = CurrentPage + 1;
        var size = Doc.GetPageSize(CurrentPage);
        _document.ApplyPdfium("Insertar página", d => d.InsertBlankPage(at, size.Width, size.Height));
        Viewer.GoToPage(at);
    }

    [RelayCommand]
    private void DuplicatePage()
    {
        var page = CurrentPage;
        var bytes = _document.Bytes;
        _document.ApplyPdfium("Duplicar página", d =>
        {
            using var source = PdfiumDocument.Load(bytes);
            d.ImportPages(source, new[] { page }, page + 1);
        });
    }

    [RelayCommand]
    private void MovePage(string? direction)
    {
        var page = SelectedPages()[0];
        var target = direction == "up" ? page - 1 : page + 1;
        if (target < 0 || target >= PageCount) return;
        _document.ApplyPdfium("Mover página", d => d.MovePages(new[] { page }, target));
        SelectedThumbIndex = target;
        Viewer.GoToPage(target);
    }

    /// <summary>Reordenar arrastrando miniaturas.</summary>
    public void MovePageTo(int from, int to)
    {
        if (from == to || from < 0 || to < 0 || from >= PageCount || to >= PageCount) return;
        _document.ApplyPdfium("Mover página", d => d.MovePages(new[] { from }, to));
        Viewer.GoToPage(to);
    }

    [RelayCommand]
    private async Task InsertFromFile()
    {
        var dialog = new OpenFileDialog
        {
            Title = "Insertar páginas desde archivo",
            Filter = "Archivos compatibles|*.pdf;*.png;*.jpg;*.jpeg;*.bmp;*.tif;*.tiff;*.docx;*.xlsx;*.pptx|PDF|*.pdf|Imágenes|*.png;*.jpg;*.jpeg;*.bmp;*.tif;*.tiff|Documentos de la suite|*.docx;*.xlsx;*.pptx",
            Multiselect = true,
        };
        if (dialog.ShowDialog(Owner) != true) return;
        var parts = new List<byte[]>();
        foreach (var file in dialog.FileNames)
        {
            var bytes = await LoadAsPdfAsync(file);
            if (bytes is not null) parts.Add(bytes);
        }
        if (parts.Count == 0) return;
        var at = CurrentPage + 1;
        _document.ApplyPdfium("Insertar páginas", d =>
        {
            var position = at;
            foreach (var part in parts)
            {
                using var source = PdfiumDocument.Load(part);
                d.ImportPages(source, Enumerable.Range(0, source.PageCount).ToArray(), position);
                position += source.PageCount;
            }
        });
    }

    /// <summary>Cualquier archivo compatible convertido a PDF (imágenes, documentos de la suite, PDF con contraseña).</summary>
    private async Task<byte[]?> LoadAsPdfAsync(string file)
    {
        var ext = Path.GetExtension(file).ToLowerInvariant();
        try
        {
            switch (ext)
            {
                case ".pdf":
                {
                    var bytes = await File.ReadAllBytesAsync(file);
                    if (!PdfiumDocument.NeedsPassword(bytes)) return bytes;
                    var pw = PasswordPrompt.Ask(Owner, Path.GetFileName(file), "Este PDF está protegido. Escriba la contraseña para usarlo.");
                    return pw is null ? null : PdfSecurity.RemoveProtection(bytes, pw);
                }
                case ".docx" or ".xlsx" or ".pptx" or ".dotx" or ".xltx" or ".potx" or ".csv" or ".txt" or ".rtf":
                    if (_document.Services.ConvertSuiteFile is null) throw new NotSupportedException("La conversión de documentos no está disponible.");
                    Mouse.Wait();
                    try { return await _document.Services.ConvertSuiteFile(file); }
                    finally { Mouse.Done(); }
                default:
                    return PdfDocumentOps.FromImages(new[] { await File.ReadAllBytesAsync(file) }, ImagePageSize.FitImage);
            }
        }
        catch (Exception ex) when (ex is IOException or InvalidDataException or NotSupportedException or PdfPasswordException or UnauthorizedAccessException or InvalidOperationException)
        {
            DialogBuilder.Error(Owner, $"No se pudo usar «{Path.GetFileName(file)}».\n\n{ex.Message}", "NovaPDF");
            return null;
        }
    }

    [RelayCommand]
    private async Task ExtractPages()
    {
        var text = DialogBuilder.Prompt(Owner, "Extraer páginas", "Páginas (ej.: 1-3, 5):", (CurrentPage + 1).ToString());
        if (text is null) return;
        var pages = PdfDocumentOps.ParseRanges(text, PageCount);
        if (pages.Count == 0) { DialogBuilder.Error(Owner, "No hay páginas válidas en ese intervalo.", "NovaPDF"); return; }
        var path = AskSavePath("PDF|*.pdf", BaseName + " (páginas)");
        if (path is null) return;
        await AtomicFileWriter.WriteAllBytesAsync(path, PdfDocumentOps.Extract(_document.Bytes, pages), CancellationToken.None);
        await OfferOpen(path);
    }

    [RelayCommand]
    private async Task SplitDocument()
    {
        var text = DialogBuilder.Prompt(Owner, "Dividir PDF", "Páginas por archivo:", "1");
        if (text is null || !int.TryParse(text, out var every) || every < 1) return;
        var dialog = new OpenFolderDialog { Title = "Carpeta donde guardar las partes" };
        if (dialog.ShowDialog(Owner) != true) return;
        var parts = PdfDocumentOps.SplitEvery(_document.Bytes, every);
        for (var i = 0; i < parts.Count; i++)
            await AtomicFileWriter.WriteAllBytesAsync(Path.Combine(dialog.FolderName, $"{BaseName} - parte {i + 1}.pdf"), parts[i], CancellationToken.None);
        DialogBuilder.Info(Owner, $"Se crearon {parts.Count} archivos en {dialog.FolderName}.", "NovaPDF");
    }

    [RelayCommand]
    private async Task MergeFiles()
    {
        var dialog = new OpenFileDialog { Title = "Combinar: archivos que se añadirán al final", Filter = "Archivos compatibles|*.pdf;*.png;*.jpg;*.jpeg;*.docx;*.xlsx;*.pptx|Todos|*.*", Multiselect = true };
        if (dialog.ShowDialog(Owner) != true) return;
        var parts = new List<byte[]> { _document.Bytes };
        foreach (var file in dialog.FileNames.OrderBy(f => f, StringComparer.CurrentCultureIgnoreCase))
            if (await LoadAsPdfAsync(file) is { } bytes) parts.Add(bytes);
        if (parts.Count > 1) _document.Apply("Combinar archivos", _ => PdfDocumentOps.Merge(parts));
    }

    // ───────────────────────────── Edición de contenido ─────────────────────────────

    [RelayCommand]
    private void Watermark()
    {
        var options = StampDialogs.Watermark(Owner, PageCount);
        if (options is null || !ConfirmRewrite(options.Value.Pages)) return;
        _document.ApplyPdfium("Marca de agua", d => PdfStamper.AddWatermark(d, options.Value.Options, options.Value.Pages));
    }

    [RelayCommand]
    private void HeaderFooter(string? mode)
    {
        var result = StampDialogs.HeaderFooter(Owner, PageCount, numbersOnly: mode == "numbers");
        if (result is null || !ConfirmRewrite(result.Value.Pages)) return;
        _document.ApplyPdfium(mode == "numbers" ? "Numerar páginas" : "Encabezado y pie", d => PdfStamper.AddHeaderFooter(d, result.Value.Options, result.Value.Pages, _document.DisplayName));
    }

    private bool HasRedactions() => _redactions.Count > 0;

    [RelayCommand(CanExecute = nameof(HasRedactions))]
    private void ApplyRedactions()
    {
        if (!DialogBuilder.Confirm(Owner, $"Se eliminará de forma permanente todo lo que hay en las {_redactions.Count} zona(s) marcadas (texto, imágenes y dibujos). Las páginas afectadas se convierten en imagen con el resto del texto buscable.\n\nNo se puede recuperar después de guardar. ¿Continuar?", "Ocultar datos")) return;
        var groups = _redactions.GroupBy(r => r.Page).ToDictionary(g => g.Key, g => (IReadOnlyList<Rect>)g.Select(r => r.Rect).ToList());
        if (_document.ApplyPdfium("Ocultar datos", d =>
            {
                foreach (var (page, rects) in groups) PdfiumEditing.Redact(d, page, rects);
            }))
        {
            _redactions.Clear();
            OnPropertyChanged(nameof(PendingRedactionCount));
            ApplyRedactionsCommand.NotifyCanExecuteChanged();
            Tool = PdfTool.Select;
        }
    }

    [RelayCommand]
    private void ClearRedactions()
    {
        _redactions.Clear();
        Viewer.RefreshOverlay();
        OnPropertyChanged(nameof(PendingRedactionCount));
        ApplyRedactionsCommand.NotifyCanExecuteChanged();
    }

    // ───────────────────────────── Formularios ─────────────────────────────

    private void CreateField(int page, Rect rect, PdfTool tool)
    {
        var kind = tool switch
        {
            PdfTool.FieldCheckBox => PdfFieldKind.CheckBox,
            PdfTool.FieldCombo => PdfFieldKind.ComboBox,
            PdfTool.FieldList => PdfFieldKind.ListBox,
            PdfTool.FieldButton => PdfFieldKind.PushButton,
            _ => PdfFieldKind.Text,
        };
        var spec = FieldDialog.Show(Owner, kind, Fields.Count + 1);
        if (spec is null) return;
        _document.Apply("Crear campo", bytes =>
        {
            using var mapper = PdfiumDocument.Load(bytes);
            return PdfForms.AddField(bytes, mapper, page, rect, kind, spec.Value.Name, spec.Value.Options, spec.Value.Label, spec.Value.Action, spec.Value.Multiline);
        });
    }

    [RelayCommand]
    private void DeleteField()
    {
        if (Fields.Count == 0)
        {
            DialogBuilder.Info(Owner, "Este documento no tiene campos de formulario.", "NovaPDF");
            return;
        }
        var b = new DialogBuilder(Owner, "Eliminar campo", 440);
        var combo = b.Row("Campo:", DialogBuilder.Combo(Fields.Select((f, i) => (i, $"{f.Name} (pág. {f.PageIndex + 1})")), 0));
        if (!b.Show(okText: "Eliminar") || combo.SelectedValue is not int index) return;
        var field = Fields[index];
        _document.Apply("Eliminar campo", bytes => PdfForms.RemoveField(bytes, field.PageIndex, field.AnnotIndex));
    }

    // ───────────────────────────── Proteger ─────────────────────────────

    [RelayCommand]
    private void Protect()
    {
        var protection = ProtectDialog.Show(Owner);
        if (protection is null) return;
        if (_document.HasSignatures)
        {
            DialogBuilder.Info(Owner, "Un documento con firmas digitales no se puede cifrar sin invalidarlas. Proteja el documento antes de firmarlo.", "NovaPDF");
            return;
        }
        _document.Protection = protection;
        _document.MarkChanged();
        DialogBuilder.Info(Owner, "La contraseña y los permisos se aplicarán al guardar el archivo.", "NovaPDF");
        OnPropertyChanged(nameof(SecurityStatus));
    }

    [RelayCommand]
    private void RemoveProtection()
    {
        if (_document.Protection is null)
        {
            DialogBuilder.Info(Owner, "Este documento no tiene contraseña.", "NovaPDF");
            return;
        }
        _document.Protection = null;
        _document.MarkChanged();
        OnPropertyChanged(nameof(SecurityStatus));
        DialogBuilder.Info(Owner, "Al guardar, el archivo quedará sin contraseña.", "NovaPDF");
    }

    // ───────────────────────────── Convertir y exportar ─────────────────────────────

    private string BaseName => Path.GetFileNameWithoutExtension(_document.DisplayName);

    private string? AskSavePath(string filter, string name)
    {
        var folder = _document.FilePath is { } p ? Path.GetDirectoryName(p) : _document.Services.Settings().DefaultFolder;
        var dialog = new SaveFileDialog { Filter = filter, FileName = name, InitialDirectory = folder, AddExtension = true, OverwritePrompt = true };
        return dialog.ShowDialog(Owner) == true ? dialog.FileName : null;
    }

    private async Task OfferOpen(string path)
    {
        if (_document.Services.OpenInSuite is { } open && DialogBuilder.Confirm(Owner, $"Se guardó «{Path.GetFileName(path)}». ¿Desea abrirlo?", "NovaPDF"))
            await open(path);
    }

    [RelayCommand]
    private async Task ConvertTo(string? format)
    {
        var (filter, ext) = format switch
        {
            "docx" => ("Documento de Word|*.docx", ".docx"),
            "xlsx" => ("Libro de Excel|*.xlsx", ".xlsx"),
            "pptx" => ("Presentación de PowerPoint|*.pptx", ".pptx"),
            "txt" => ("Texto|*.txt", ".txt"),
            "pdfa" => ("PDF/A|*.pdf", ".pdf"),
            _ => ("", ""),
        };
        if (ext.Length == 0) return;
        var path = AskSavePath(filter, BaseName + (format == "pdfa" ? " (PDF-A)" : ""));
        if (path is null) return;
        try
        {
            Mouse.Wait();
            var bytes = format switch
            {
                "docx" => PdfConverters.ToDocx(Doc, BaseName),
                "xlsx" => PdfConverters.ToXlsx(Doc, BaseName),
                "pptx" => PdfConverters.ToPptx(Doc, _document.Bytes, BaseName),
                "txt" => System.Text.Encoding.UTF8.GetPreamble().Concat(System.Text.Encoding.UTF8.GetBytes(PdfDocumentOps.ExtractText(Doc))).ToArray(),
                _ => PdfDocumentOps.ToPdfA(Doc, PdfQuality.Standard, PdfDocumentOps.ReadMetadata(Doc).Title is { Length: > 0 } t ? t : BaseName, Author),
            };
            await AtomicFileWriter.WriteAllBytesAsync(path, bytes, CancellationToken.None);
        }
        catch (Exception ex) when (ex is IOException or InvalidDataException or InvalidOperationException or UnauthorizedAccessException or NotSupportedException)
        {
            DialogBuilder.Error(Owner, "No se pudo convertir el documento.\n\n" + ex.Message, "NovaPDF");
            return;
        }
        finally
        {
            Mouse.Done();
        }
        if (format == "txt") DialogBuilder.Info(Owner, $"Texto guardado en {path}.", "NovaPDF");
        else await OfferOpen(path);
    }

    [RelayCommand]
    private async Task ExportImages()
    {
        var b = new DialogBuilder(Owner, "Exportar páginas como imágenes", 440);
        var format = b.Row("Formato:", DialogBuilder.Combo(new[] { ("png", "PNG (sin pérdida)"), ("jpg", "JPEG (más pequeño)") }, "png"));
        var dpi = b.Row("Resolución:", DialogBuilder.Combo(new[] { (96, "96 ppp (pantalla)"), (150, "150 ppp"), (300, "300 ppp (impresión)") }, 150));
        var range = b.Row("Páginas:", DialogBuilder.Box($"1-{PageCount}"));
        if (!b.Show(okText: "Exportar")) return;
        var pages = PdfDocumentOps.ParseRanges(range.Text, PageCount);
        var dialog = new OpenFolderDialog { Title = "Carpeta de destino" };
        if (pages.Count == 0 || dialog.ShowDialog(Owner) != true) return;
        var jpeg = (string)format.SelectedValue == "jpg";
        Mouse.Wait();
        try
        {
            foreach (var p in pages)
                await AtomicFileWriter.WriteAllBytesAsync(Path.Combine(dialog.FolderName, $"{BaseName} - página {p + 1}.{(jpeg ? "jpg" : "png")}"),
                    PdfDocumentOps.RenderPageImage(Doc, p, (int)dpi.SelectedValue, jpeg), CancellationToken.None);
        }
        finally
        {
            Mouse.Done();
        }
        DialogBuilder.Info(Owner, $"Se exportaron {pages.Count} imagen(es) a {dialog.FolderName}.", "NovaPDF");
    }

    [RelayCommand]
    private void Compress()
    {
        var b = new DialogBuilder(Owner, "Comprimir y optimizar", 460);
        var level = b.Row("Nivel:", DialogBuilder.Combo(new[] { (150, "Equilibrado (150 ppp)"), (100, "Máximo (100 ppp)"), (220, "Ligero (220 ppp)") }, 150));
        b.Note("Reduce la resolución de las imágenes grandes, vuelve a comprimirlas y elimina objetos sin uso.");
        if (!b.Show(okText: "Comprimir") || !ConfirmRewrite(AllPages)) return;
        var dpi = (int)level.SelectedValue;
        var before = _document.Bytes.Length;
        if (_document.Apply("Comprimir", bytes =>
            {
                using var d = PdfiumDocument.Load(bytes);
                PdfiumEditing.CompressImages(d, dpi, dpi <= 100 ? 55 : 72);
                var optimized = PdfDocumentOps.Optimize(d.Save());
                return optimized.Length < bytes.Length ? optimized : bytes;
            }))
            DialogBuilder.Info(Owner, $"Tamaño: {before / 1024:N0} KB → {_document.Bytes.Length / 1024:N0} KB.", "NovaPDF");
        else DialogBuilder.Info(Owner, "El documento ya estaba optimizado.", "NovaPDF");
    }

    [RelayCommand]
    private async Task Ocr()
    {
        var languages = PdfConverters.OcrLanguages();
        if (languages.Count == 0)
        {
            DialogBuilder.Error(Owner, "Windows no tiene instalado ningún idioma de reconocimiento de texto. Añada el español o el inglés en Configuración > Hora e idioma > Idioma y región.", "OCR");
            return;
        }
        var b = new DialogBuilder(Owner, "Reconocer texto (OCR)", 460);
        var lang = b.Row("Idioma:", DialogBuilder.Combo(languages.Select(l => (l, l)), languages.FirstOrDefault(l => l.StartsWith("es", StringComparison.OrdinalIgnoreCase)) ?? languages[0]));
        var range = b.Row("Páginas:", DialogBuilder.Box($"1-{PageCount}"));
        var onlyScans = b.Row("Sólo páginas sin texto:", new System.Windows.Controls.CheckBox { IsChecked = true });
        b.Note("Usa el OCR integrado de Windows, sin conexión. El texto reconocido se añade como capa invisible: la página se ve igual pero se puede buscar y copiar, y convertir a Word.");
        if (!b.Show(okText: "Reconocer")) return;
        var pages = PdfDocumentOps.ParseRanges(range.Text, PageCount).Where(p => onlyScans.IsChecked != true || Doc.GetPageText(p).Trim().Length < 20).ToList();
        if (pages.Count == 0)
        {
            DialogBuilder.Info(Owner, "Las páginas elegidas ya tienen texto.", "OCR");
            return;
        }
        Dictionary<int, List<(string Text, Rect Box)>> words;
        try
        {
            Mouse.Wait();
            words = await PdfConverters.RecognizeAsync(Doc, pages, (string)lang.SelectedValue);
        }
        catch (NotSupportedException ex)
        {
            DialogBuilder.Error(Owner, ex.Message, "OCR");
            return;
        }
        finally
        {
            Mouse.Done();
        }
        if (!ConfirmRewrite(words.Keys)) return;
        var total = words.Values.Sum(w => w.Count);
        if (total == 0)
        {
            DialogBuilder.Info(Owner, "No se reconoció texto en las páginas elegidas.", "OCR");
            return;
        }
        _document.ApplyPdfium("Reconocer texto", d =>
        {
            foreach (var (page, list) in words) PdfiumEditing.AddInvisibleWords(d, page, list);
        });
        DialogBuilder.Info(Owner, $"Se reconocieron {total} palabras en {words.Count} página(s). Ya se puede buscar y copiar el texto.", "OCR");
    }

    // ───────────────────────────── Crear PDF ─────────────────────────────

    [RelayCommand]
    private async Task CreateFrom(string? source)
    {
        byte[]? bytes = null;
        switch (source)
        {
            case "images":
            {
                var dialog = new OpenFileDialog { Title = "Crear PDF desde imágenes", Filter = "Imágenes|*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.tif;*.tiff", Multiselect = true };
                if (dialog.ShowDialog(Owner) != true) return;
                var b = new DialogBuilder(Owner, "Tamaño de página", 400);
                var size = b.Row("Páginas:", DialogBuilder.Combo(new[] { (ImagePageSize.Letter, "Carta"), (ImagePageSize.A4, "A4"), (ImagePageSize.FitImage, "Tamaño de cada imagen") }, ImagePageSize.Letter));
                if (!b.Show()) return;
                bytes = PdfDocumentOps.FromImages(dialog.FileNames.Select(File.ReadAllBytes).ToList(), (ImagePageSize)size.SelectedValue);
                break;
            }
            case "scanner":
            {
                var images = new List<byte[]>();
                try
                {
                    while (PdfConverters.Scan() is { } scan)
                    {
                        images.Add(scan);
                        if (!DialogBuilder.Confirm(Owner, $"Página {images.Count} digitalizada. ¿Digitalizar otra?", "Escáner")) break;
                    }
                }
                catch (Exception ex) when (ex is NotSupportedException or System.Runtime.InteropServices.COMException)
                {
                    DialogBuilder.Error(Owner, ex.Message, "Escáner");
                }
                if (images.Count == 0) return;
                bytes = PdfDocumentOps.FromImages(images, ImagePageSize.Letter);
                break;
            }
            case "file":
            {
                var dialog = new OpenFileDialog { Title = "Crear PDF desde un documento", Filter = "Documentos de la suite|*.docx;*.xlsx;*.pptx;*.txt;*.rtf;*.csv" };
                if (dialog.ShowDialog(Owner) != true) return;
                bytes = await LoadAsPdfAsync(dialog.FileName);
                break;
            }
        }
        if (bytes is null) return;
        var path = AskSavePath("PDF|*.pdf", "Nuevo PDF");
        if (path is null) return;
        await AtomicFileWriter.WriteAllBytesAsync(path, bytes, CancellationToken.None);
        if (_document.Services.OpenInSuite is { } open) await open(path);
    }

    // ───────────────────────────── Marcadores y propiedades ─────────────────────────────

    [RelayCommand]
    private void AddBookmark(BookmarkItem? parent)
    {
        var title = DialogBuilder.Prompt(Owner, "Nuevo marcador", "Título:", $"Página {CurrentPage + 1}");
        if (string.IsNullOrWhiteSpace(title)) return;
        var page = CurrentPage;
        _document.Apply("Agregar marcador", bytes => PdfDocumentOps.AddBookmark(bytes, title, page, parent?.Path));
    }

    [RelayCommand]
    private void RenameBookmark(BookmarkItem? item)
    {
        if (item is null) return;
        var title = DialogBuilder.Prompt(Owner, "Cambiar nombre", "Título:", item.Title);
        if (string.IsNullOrWhiteSpace(title) || title == item.Title) return;
        _document.Apply("Cambiar nombre del marcador", bytes => PdfDocumentOps.RenameBookmark(bytes, item.Path, title));
    }

    [RelayCommand]
    private void DeleteBookmark(BookmarkItem? item)
    {
        if (item is null) return;
        _document.Apply("Eliminar marcador", bytes => PdfDocumentOps.DeleteBookmark(bytes, item.Path));
    }

    [RelayCommand]
    private void Properties()
    {
        var meta = PdfDocumentOps.ReadMetadata(Doc);
        var b = new DialogBuilder(Owner, "Propiedades del documento", 480);
        var title = b.Row("Título:", DialogBuilder.Box(meta.Title));
        var author = b.Row("Autor:", DialogBuilder.Box(meta.Author));
        var subject = b.Row("Asunto:", DialogBuilder.Box(meta.Subject));
        var keywords = b.Row("Palabras clave:", DialogBuilder.Box(meta.Keywords));
        b.Note($"{PageCount} página(s) · {_document.Bytes.Length / 1024:N0} KB · {Doc.GetPageSize(0).Width:0} × {Doc.GetPageSize(0).Height:0} pt");
        if (!b.Show()) return;
        var updated = new PdfMetadata(title.Text, author.Text, subject.Text, keywords.Text);
        if (updated != meta) _document.Apply("Propiedades", bytes => PdfDocumentOps.WriteMetadata(bytes, updated));
    }

    [RelayCommand]
    private void Print()
    {
        PdfPrinter.Print(Owner, Doc, _document.DisplayName);
    }

    /// <summary>Pestaña «IA»: pide al shell que abra el asistente con una tarea.</summary>
    [RelayCommand]
    private void Assistant(string? action) => NovaOffice.Core.Modules.AssistantRequests.Request(_document, action ?? "panel");
}
