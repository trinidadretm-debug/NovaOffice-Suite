using System.Collections.ObjectModel;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using System.Windows.Threading;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Microsoft.Win32;
using NovaOffice.Proofing;
using NovaOffice.Writer.Editing;
using NovaOffice.Writer.Model;
using NovaOffice.Writer.Printing;
using NovaOffice.Writer.Views;

namespace NovaOffice.Writer.ViewModels;

public sealed record StyleItem(string Id, string Name, FontFamily Font, double Size, Brush Color, FontWeight Weight, FontStyle Style);

public sealed record HeadingItem(string Text, int Level, Paragraph Paragraph)
{
    public Thickness Indent => new((Level - 1) * 14, 0, 0, 0);
}

public sealed record ColorOption(string Name, string Hex)
{
    public Brush Brush => Hex == "none" ? Brushes.Transparent : new SolidColorBrush((Color)ColorConverter.ConvertFromString(Hex));
}

/// <summary>Estado de la cinta y comandos de NovaWriter.</summary>
public sealed partial class WriterViewModel : ObservableObject
{
    private readonly WriterDocument _document;
    private readonly ProofingController _proofing;
    private readonly DispatcherTimer _statsTimer;
    private bool _syncing;
    private bool _stateQueued;
    private Action? _formatPainter;
    private FindReplaceWindow? _findWindow;

    public WriterViewModel(WriterDocument document, EditorController editor, ProofingController proofing)
    {
        _document = document;
        Editor = editor;
        _proofing = proofing;
        RefreshStyles();
        _statsTimer = new DispatcherTimer(DispatcherPriority.Background) { Interval = TimeSpan.FromMilliseconds(600) };
        _statsTimer.Tick += (_, _) =>
        {
            _statsTimer.Stop();
            UpdateStatistics();
            UpdateHeadings();
        };

        editor.Rtb.SelectionChanged += (_, _) => QueueStateRefresh();
        editor.Rtb.TextChanged += (_, _) =>
        {
            _statsTimer.Stop();
            _statsTimer.Start();
        };
        editor.TrackChanges.ChangesUpdated += (_, _) => OnPropertyChanged(nameof(ChangesText));
        proofing.IssuesUpdated += (_, _) => OnPropertyChanged(nameof(SpellStatusText));
        Proofing.RulesChanged += (_, _) => Application.Current?.Dispatcher.BeginInvoke(() =>
        {
            OnPropertyChanged(nameof(LanguageText));
            OnPropertyChanged(nameof(AutoCorrectEnabled));
            OnPropertyChanged(nameof(SpellEnabled));
        });
        UpdateStatistics();
        UpdateHeadings();
        RefreshPage();
        QueueStateRefresh();
    }

    public EditorController Editor { get; }
    public WriterDocumentModel Model => _document.Model;
    private ProofingService Proofing => _document.Services.Proofing;

    public static IReadOnlyList<string> FontFamilies { get; } =
        Fonts.SystemFontFamilies.Select(f => f.Source).OrderBy(n => n, StringComparer.CurrentCultureIgnoreCase).ToList();

    public static IReadOnlyList<string> FontSizes { get; } =
        new[] { "8", "9", "10", "10.5", "11", "12", "14", "16", "18", "20", "22", "24", "26", "28", "36", "48", "72" };

    public static IReadOnlyList<ColorOption> TextColors { get; } = new[]
    {
        new ColorOption("Negro", "#000000"), new ColorOption("Gris oscuro", "#404040"), new ColorOption("Gris", "#808080"),
        new ColorOption("Rojo oscuro", "#C00000"), new ColorOption("Rojo", "#FF0000"), new ColorOption("Naranja", "#ED7D31"),
        new ColorOption("Dorado", "#BF8F00"), new ColorOption("Verde", "#70AD47"), new ColorOption("Verde oscuro", "#00703C"),
        new ColorOption("Azul claro", "#5B9BD5"), new ColorOption("Azul", "#2B579A"), new ColorOption("Azul marino", "#002060"),
        new ColorOption("Morado", "#7030A0"),
    };

    public static IReadOnlyList<ColorOption> HighlightColors { get; } = new[]
    {
        new ColorOption("Amarillo", "#FFFF00"), new ColorOption("Verde brillante", "#00FF00"), new ColorOption("Turquesa", "#00FFFF"),
        new ColorOption("Rosa", "#FF00FF"), new ColorOption("Gris", "#D3D3D3"), new ColorOption("Sin color", "none"),
    };

    public ObservableCollection<StyleItem> Styles { get; } = new();
    public ObservableCollection<HeadingItem> Headings { get; } = new();
    public ObservableCollection<DocComment> Comments => Model.Comments;
    public ObservableCollection<Footnote> Footnotes => Model.Footnotes;

    // ─────────────────────────────── Estado de la selección ───────────────────────────────

    [ObservableProperty] private string? _selectedFont;
    [ObservableProperty] private string? _selectedFontSize;
    [ObservableProperty] private bool _isBold;
    [ObservableProperty] private bool _isItalic;
    [ObservableProperty] private bool _isUnderline;
    [ObservableProperty] private bool _isStrike;
    [ObservableProperty] private bool _isSuperscript;
    [ObservableProperty] private bool _isSubscript;
    [ObservableProperty] private TextAlignment _alignment;
    [ObservableProperty] private string _currentStyleId = StyleSet.NormalId;
    [ObservableProperty] private bool _inTable;
    [ObservableProperty] private bool _onHyperlink;
    [ObservableProperty] private string _spaceBefore = "0";
    [ObservableProperty] private string _spaceAfter = "8";
    [ObservableProperty] private string _lineSpacingText = "1.15";
    [ObservableProperty] private bool _isFormatPainterActive;

    public bool AlignLeft => Alignment == TextAlignment.Left;
    public bool AlignCenter => Alignment == TextAlignment.Center;
    public bool AlignRight => Alignment == TextAlignment.Right;
    public bool AlignJustify => Alignment == TextAlignment.Justify;

    partial void OnAlignmentChanged(TextAlignment value)
    {
        OnPropertyChanged(nameof(AlignLeft));
        OnPropertyChanged(nameof(AlignCenter));
        OnPropertyChanged(nameof(AlignRight));
        OnPropertyChanged(nameof(AlignJustify));
    }

    partial void OnSelectedFontChanged(string? value)
    {
        if (_syncing || string.IsNullOrWhiteSpace(value)) return;
        Editor.SetFontFamily(value);
    }

    partial void OnSelectedFontSizeChanged(string? value)
    {
        if (_syncing || !double.TryParse(value?.Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out var pt)) return;
        Editor.SetFontSize(pt);
    }

    partial void OnSpaceBeforeChanged(string value)
    {
        if (!_syncing && TryNumber(value, out var pt)) Editor.SetParagraphSpacing(pt, null);
    }

    partial void OnSpaceAfterChanged(string value)
    {
        if (!_syncing && TryNumber(value, out var pt)) Editor.SetParagraphSpacing(null, pt);
    }

    private static bool TryNumber(string? text, out double value) =>
        double.TryParse(text?.Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out value);

    private void QueueStateRefresh()
    {
        if (_stateQueued) return;
        _stateQueued = true;
        Application.Current?.Dispatcher.BeginInvoke(DispatcherPriority.Background, RefreshSelectionState);
    }

    private void RefreshSelectionState()
    {
        _stateQueued = false;
        if (_formatPainter is not null && !Editor.Rtb.Selection.IsEmpty && System.Windows.Input.Mouse.LeftButton == System.Windows.Input.MouseButtonState.Released)
        {
            var painter = _formatPainter;
            _formatPainter = null;
            IsFormatPainterActive = false;
            painter();
        }

        var s = Editor.GetSelectionState();
        _syncing = true;
        try
        {
            SelectedFont = s.FontFamily;
            SelectedFontSize = s.FontSizePt?.ToString(CultureInfo.InvariantCulture);
            IsBold = s.Bold;
            IsItalic = s.Italic;
            IsUnderline = s.Underline;
            IsStrike = s.Strike;
            IsSuperscript = s.Superscript;
            IsSubscript = s.Subscript;
            Alignment = s.Alignment;
            CurrentStyleId = s.StyleId;
            InTable = s.InTable;
            OnHyperlink = s.OnHyperlink;
            SpaceBefore = s.SpaceBeforePt.ToString(CultureInfo.InvariantCulture);
            SpaceAfter = s.SpaceAfterPt.ToString(CultureInfo.InvariantCulture);
            LineSpacingText = s.LineSpacing.ToString("0.##", CultureInfo.InvariantCulture);
        }
        finally
        {
            _syncing = false;
        }
    }

    public void RefreshStyles()
    {
        Styles.Clear();
        foreach (var s in Model.Styles.Styles)
            Styles.Add(new StyleItem(s.Id, s.Name, new FontFamily(s.FontFamily), Math.Min(Units.PtToDip(s.FontSizePt), 22),
                new SolidColorBrush((Color)ColorConverter.ConvertFromString(s.Color)), s.Bold ? FontWeights.Bold : FontWeights.Normal,
                s.Italic ? FontStyles.Italic : FontStyles.Normal));
    }

    // ─────────────────────────────── Página y vista ───────────────────────────────

    [ObservableProperty] private double _zoom = 1.0;
    [ObservableProperty] private double _pageWidth;
    [ObservableProperty] private double _pageHeight;
    [ObservableProperty] private Thickness _pageTextPadding;
    [ObservableProperty] private double _marginTop;
    [ObservableProperty] private double _marginBottom;
    [ObservableProperty] private string _headerPreview = "";
    [ObservableProperty] private string _footerPreview = "";
    [ObservableProperty] private bool _showNavigation;
    [ObservableProperty] private bool _showComments;
    [ObservableProperty] private string _wordsText = "";
    [ObservableProperty] private string _navigationSearch = "";

    public string ZoomText => $"{Math.Round(Zoom * 100)} %";

    partial void OnZoomChanged(double value)
    {
        var clamped = Math.Clamp(Math.Round(value, 2), 0.3, 3.0);
        if (Math.Abs(clamped - value) > 0.001) Zoom = clamped;
        OnPropertyChanged(nameof(ZoomText));
    }

    public void RefreshPage()
    {
        var ps = Model.PageSetup;
        PageWidth = ps.Width;
        PageHeight = ps.Height;
        PageTextPadding = new Thickness(ps.MarginLeft, 0, ps.MarginRight, 0);
        MarginTop = ps.MarginTop;
        MarginBottom = ps.MarginBottom;
        var hf = Model.HeaderFooter;
        HeaderPreview = HeaderFooter.Resolve(hf.HeaderText, 1, 1) + (hf.PageNumbers == PageNumberPosition.HeaderRight ? "\t\t#" : "");
        FooterPreview = HeaderFooter.Resolve(hf.FooterText, 1, 1) + (hf.PageNumbers is PageNumberPosition.FooterCenter or PageNumberPosition.FooterRight ? "    · Página #" : "");
        OnPropertyChanged(nameof(ColumnsText));
    }

    public string ColumnsText => Model.PageSetup.Columns > 1 ? $"{Model.PageSetup.Columns} columnas (visibles en vista previa e impresión)" : "";

    private void UpdateStatistics()
    {
        var stats = Editor.Statistics();
        WordsText = stats.Words == 1 ? "1 palabra" : $"{stats.Words:N0} palabras";
    }

    private void UpdateHeadings()
    {
        Headings.Clear();
        foreach (var h in Model.Headings())
        {
            var text = WriterDocumentModel.PlainText(h).Trim();
            if (text.Length > 0) Headings.Add(new HeadingItem(text, Model.Styles.Get(WriterProps.GetStyleId(h)).OutlineLevel, h));
        }
    }

    public string ChangesText
    {
        get
        {
            var count = Editor.TrackChanges.AllChanges().Count;
            return Editor.TrackChanges.Enabled ? $"Control de cambios: activado ({count})" : count > 0 ? $"{count} cambios sin revisar" : "";
        }
    }

    public bool TrackChangesEnabled
    {
        get => Editor.TrackChanges.Enabled;
        set
        {
            Editor.TrackChanges.Enabled = value;
            OnPropertyChanged();
            OnPropertyChanged(nameof(ChangesText));
            _document.MarkChanged();
        }
    }

    [RelayCommand] private void ToggleTrackChanges() => TrackChangesEnabled = !TrackChangesEnabled;

    // ─────────────────────────────── Revisión (barra de estado) ───────────────────────────────

    public string LanguageText => Proofing.Language.DisplayName;

    public string SpellStatusText => !SpellEnabled ? "Revisión desactivada"
        : _proofing.IssueCount == 0 ? "Sin errores" : $"{_proofing.IssueCount} por revisar";

    public bool SpellEnabled
    {
        get => _document.Services.Settings().SpellCheckEnabled;
        set
        {
            var s = _document.Services.Settings().Clone();
            s.SpellCheckEnabled = value;
            s.BackgroundGrammarEnabled = value;
            _document.Services.SaveSettings(s);
            OnPropertyChanged();
            OnPropertyChanged(nameof(SpellStatusText));
        }
    }

    public bool AutoCorrectEnabled
    {
        get => _document.Services.Settings().AutoCorrectEnabled;
        set
        {
            var s = _document.Services.Settings().Clone();
            s.AutoCorrectEnabled = value;
            _document.Services.SaveSettings(s);
            OnPropertyChanged();
        }
    }

    public static IReadOnlyList<ProofingLanguage> Languages => ProofingLanguage.All;

    [RelayCommand]
    private void SetLanguage(ProofingLanguage language)
    {
        var s = _document.Services.Settings().Clone();
        s.SpellCheckLanguage = language.Code;
        _document.Services.SaveSettings(s);
        OnPropertyChanged(nameof(LanguageText));
    }

    // ─────────────────────────────── Comandos: Inicio ───────────────────────────────

    [RelayCommand] private void Bold() { Editor.ToggleBold(); QueueStateRefresh(); }
    [RelayCommand] private void Italic() { Editor.ToggleItalic(); QueueStateRefresh(); }
    [RelayCommand] private void Underline() { Editor.ToggleUnderline(); QueueStateRefresh(); }
    [RelayCommand] private void Strike() { Editor.ToggleStrike(); QueueStateRefresh(); }
    [RelayCommand] private void Superscript() { Editor.ToggleBaseline(BaselineAlignment.Superscript); QueueStateRefresh(); }
    [RelayCommand] private void Subscript() { Editor.ToggleBaseline(BaselineAlignment.Subscript); QueueStateRefresh(); }
    [RelayCommand] private void GrowFont() { Editor.GrowFont(true); QueueStateRefresh(); }
    [RelayCommand] private void ShrinkFont() { Editor.GrowFont(false); QueueStateRefresh(); }
    [RelayCommand] private void ClearFormatting() { Editor.ClearFormatting(); QueueStateRefresh(); }
    [RelayCommand] private void ChangeCase(string upper) => Editor.ChangeCase(upper == "upper");

    [RelayCommand]
    private void FormatPainter()
    {
        _formatPainter = Editor.CaptureFormat();
        IsFormatPainterActive = true;
        Editor.Rtb.Focus();
    }

    [RelayCommand] private void FontColor(ColorOption color) => Editor.SetForeground((Color)ColorConverter.ConvertFromString(color.Hex));

    [RelayCommand]
    private void Highlight(ColorOption color) =>
        Editor.SetHighlight(color.Hex == "none" ? null : (Color)ColorConverter.ConvertFromString(color.Hex));

    [RelayCommand]
    private void Align(string alignment)
    {
        Editor.SetAlignment(Enum.Parse<TextAlignment>(alignment));
        QueueStateRefresh();
    }

    [RelayCommand]
    private void LineSpacing(string value)
    {
        if (TryNumber(value, out var m)) Editor.SetLineSpacing(m);
        QueueStateRefresh();
    }

    [RelayCommand] private void Bullets() => Editor.ToggleBullets();
    [RelayCommand] private void Numbering() => Editor.ToggleNumbering();
    [RelayCommand] private void ListMarker(string marker) => Editor.SetListMarker(Enum.Parse<TextMarkerStyle>(marker));
    [RelayCommand] private void Indent(string direction) => Editor.ChangeIndent(direction == "in");

    [RelayCommand]
    private void ApplyStyle(StyleItem style)
    {
        Editor.ApplyStyle(style.Id);
        QueueStateRefresh();
    }

    [RelayCommand]
    private void ModifyStyle(StyleItem? style)
    {
        var def = Model.Styles.Get(style?.Id ?? CurrentStyleId).Clone();
        if (Dialogs.EditStyle(Owner, def) is not { } updated) return;
        Editor.UpdateStyle(updated);
        RefreshStyles();
    }

    [RelayCommand]
    private void UpdateStyleFromSelection()
    {
        Editor.UpdateStyle(Editor.StyleFromSelection(CurrentStyleId));
        RefreshStyles();
    }

    [RelayCommand]
    private void Find(string mode)
    {
        if (_findWindow is null || !_findWindow.IsLoaded)
        {
            _findWindow = new FindReplaceWindow(Editor) { Owner = Owner };
            _findWindow.Show();
        }
        _findWindow.Activate();
        _findWindow.Prepare(mode == "replace", Editor.Rtb.Selection.IsEmpty ? null : Editor.Rtb.Selection.Text);
    }

    [RelayCommand]
    private void NavigationFind()
    {
        if (!Editor.FindNext(NavigationSearch, new FindOptions(false, false)))
            Dialogs.Info(Owner, $"No se encontró «{NavigationSearch}».");
    }

    [RelayCommand]
    private void GoToHeading(HeadingItem heading)
    {
        Editor.Rtb.Selection.Select(heading.Paragraph.ContentStart, heading.Paragraph.ContentStart);
        heading.Paragraph.BringIntoView();
        Editor.Rtb.Focus();
    }

    // ─────────────────────────────── Comandos: Insertar ───────────────────────────────

    [RelayCommand] private void PageBreak() => Editor.InsertPageBreak();

    [RelayCommand]
    private void InsertTable(string? size)
    {
        if (size is not null && size.Split('x') is [var r, var c] && int.TryParse(r, out var rows) && int.TryParse(c, out var cols))
        {
            Editor.InsertTable(rows, cols);
            return;
        }
        if (Dialogs.TableSize(Owner) is var (rr, cc)) Editor.InsertTable(rr, cc);
    }

    [RelayCommand] private void TableRow(string where) { if (!Editor.InsertRow(where == "below")) NotInTable(); }
    [RelayCommand] private void TableColumn(string where) { if (!Editor.InsertColumn(where == "right")) NotInTable(); }
    [RelayCommand] private void DeleteRow() { if (!Editor.DeleteRow()) NotInTable(); }
    [RelayCommand] private void DeleteColumn() { if (!Editor.DeleteColumn()) NotInTable(); }
    [RelayCommand] private void DeleteTable() { if (!Editor.DeleteTable()) NotInTable(); }

    [RelayCommand]
    private void CellShading(ColorOption color) =>
        Editor.SetCellShading(color.Hex == "none" ? null : (Color)ColorConverter.ConvertFromString(color.Hex));

    private void NotInTable() => Dialogs.Info(Owner, "Coloque el cursor dentro de una tabla.");

    [RelayCommand]
    private void InsertImage()
    {
        var dialog = new OpenFileDialog
        {
            Filter = "Imágenes|*.png;*.jpg;*.jpeg;*.gif;*.bmp|Todos los archivos|*.*",
            Title = "Insertar imagen",
            InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.MyPictures),
        };
        if (dialog.ShowDialog(Owner) != true) return;
        try
        {
            Editor.InsertImage(dialog.FileName);
        }
        catch (Exception ex) when (ex is IOException or NotSupportedException or UnauthorizedAccessException or ArgumentException)
        {
            Dialogs.Error(Owner, $"No se pudo insertar la imagen.\n\n{ex.Message}");
        }
    }

    [RelayCommand]
    private void ResizeImage()
    {
        if (EditorController.SelectedImage(Editor.Rtb) is not { } image)
        {
            Dialogs.Info(Owner, "Seleccione primero una imagen (haga clic sobre ella).");
            return;
        }
        if (Dialogs.Prompt(Owner, "Tamaño de imagen", "Porcentaje del tamaño actual:", "100") is { } text && TryNumber(text, out var pct) && pct > 0)
            Editor.ResizeImage(image, pct);
    }

    [RelayCommand] private void InsertShape(string kind) => Editor.InsertShape(Enum.Parse<ShapeKind>(kind));

    [RelayCommand]
    private void Hyperlink()
    {
        var selected = Editor.Rtb.Selection.Text;
        if (Dialogs.Hyperlink(Owner, selected) is not var (address, text)) return;
        try
        {
            Editor.InsertHyperlink(address, text);
        }
        catch (FormatException ex)
        {
            Dialogs.Error(Owner, ex.Message);
        }
    }

    [RelayCommand] private void RemoveHyperlink() => Editor.RemoveHyperlink();

    [RelayCommand]
    private void HeaderFooterDialog()
    {
        if (Dialogs.HeaderFooter(Owner, Model.HeaderFooter.Clone()) is not { } hf) return;
        Editor.SetHeaderFooter(hf);
        RefreshPage();
    }

    [RelayCommand]
    private void PageNumbers(string position)
    {
        var hf = Model.HeaderFooter.Clone();
        hf.PageNumbers = Enum.Parse<PageNumberPosition>(position);
        Editor.SetHeaderFooter(hf);
        RefreshPage();
    }

    [RelayCommand]
    private void InsertFootnote()
    {
        ShowFootnotesRequested?.Invoke(this, Editor.InsertFootnote());
    }

    [RelayCommand]
    private void InsertEndnote() => ShowFootnotesRequested?.Invoke(this, Editor.InsertFootnote(endnote: true));

    [RelayCommand]
    private void Citation()
    {
        if (Model.Sources.Count == 0)
        {
            if (ReferenceDialogs.EditSource(Owner, null, Model.Sources) is not { } first) return;
            Editor.SetSources(new[] { first });
            Editor.InsertCitation(first);
            return;
        }
        if (ReferenceDialogs.PickSource(Owner, Model.Sources) is { } source) Editor.InsertCitation(source);
    }

    [RelayCommand]
    private void ManageSources()
    {
        if (ReferenceDialogs.Sources(Owner, Model.Sources) is { } sources) Editor.SetSources(sources);
    }

    [RelayCommand] private void Bibliography() => Editor.InsertOrUpdateBibliography();

    // ─────────────────────────────── Comandos: Correspondencia ───────────────────────────────

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(MergeStatus))]
    private IO.MergeData? _mergeData;

    public string MergeStatus => MergeData is { } d ? $"{d.Name}: {d.Records.Count} destinatario(s)" : "Sin lista de destinatarios";

    [RelayCommand]
    private void MergeSource()
    {
        var dialog = new OpenFileDialog { Filter = "Lista de destinatarios (*.xlsx;*.csv)|*.xlsx;*.csv", Title = "Elegir la lista de destinatarios" };
        if (dialog.ShowDialog(Owner) != true) return;
        try
        {
            MergeData = IO.MergeData.Load(dialog.FileName);
        }
        catch (Exception ex) when (ex is InvalidDataException or IOException or UnauthorizedAccessException)
        {
            Dialogs.Error(Owner, "No se pudo leer la lista.\n\n" + ex.Message);
        }
    }

    private bool RequireMergeData()
    {
        if (MergeData is null) MergeSource();
        return MergeData is not null;
    }

    [RelayCommand]
    private void InsertMergeField()
    {
        if (RequireMergeData() && ReferenceDialogs.PickField(Owner, MergeData!.Fields) is { } name) Editor.InsertMergeField(name);
    }

    /// <summary>Comprueba que el documento se puede combinar con la lista elegida.</summary>
    private bool ReadyToMerge()
    {
        if (!RequireMergeData()) return false;
        if (!WriterDocumentModel.AllInlines(Model.Document.Blocks).OfType<Run>().Any(r => r.Tag is MergeField))
        {
            Dialogs.Info(Owner, "El documento no tiene campos. Use «Insertar campo» donde deba aparecer el nombre, la dirección…");
            return false;
        }
        var missing = IO.MailMerge.MissingFields(Model, MergeData!);
        return missing.Count == 0 || Dialogs.Confirm(Owner, $"La lista no tiene estas columnas y quedarán en blanco: {string.Join(", ", missing)}.\n\n¿Continuar?");
    }

    [RelayCommand]
    private void Merge(string mode)
    {
        if (!ReadyToMerge()) return;
        var records = MergeData!.Records;
        var name = Path.GetFileNameWithoutExtension(_document.DisplayName);
        try
        {
            switch (mode)
            {
                case "preview":
                    new PrintPreviewWindow(IO.DocxReader.Read(IO.MailMerge.Combine(Model, records.Take(20).ToList())), name + " (vista previa)") { Owner = Owner }.Show();
                    break;
                case "print":
                    PrintService.Print(IO.DocxReader.Read(IO.MailMerge.Combine(Model, records)), name, Owner);
                    break;
                case "document":
                    var combined = new WriterDocument(IO.DocxReader.Read(IO.MailMerge.Combine(Model, records)), null, _document.Services, startDirty: true, displayName: name + " (combinado)");
                    _document.Services.ShowDocument?.Invoke(combined);
                    break;
                default:
                    var dialog = new OpenFolderDialog { Title = "Carpeta para guardar un archivo por destinatario" };
                    if (dialog.ShowDialog(Owner) != true) return;
                    var saved = SaveMerged(dialog.FolderName, records, mode == "pdf");
                    Dialogs.Info(Owner, $"Se guardaron {saved} archivos en {dialog.FolderName}.");
                    break;
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or InvalidDataException or InvalidOperationException)
        {
            Dialogs.Error(Owner, "No se pudo combinar la correspondencia.\n\n" + ex.Message);
        }
    }

    private int SaveMerged(string folder, IReadOnlyList<IReadOnlyDictionary<string, string>> records, bool pdf)
    {
        var digits = records.Count.ToString(CultureInfo.InvariantCulture).Length;
        for (var i = 0; i < records.Count; i++)
        {
            var label = string.Concat((records[i].Values.FirstOrDefault(v => v.Trim().Length > 0) ?? "").Where(c => !Path.GetInvalidFileNameChars().Contains(c))).Trim();
            if (label.Length > 60) label = label[..60];
            var baseName = (i + 1).ToString("D" + digits, CultureInfo.InvariantCulture) + (label.Length > 0 ? " - " + label.TrimEnd('.', ' ') : "");
            var path = Path.Combine(folder, baseName + (pdf ? ".pdf" : ".docx"));
            // Nunca se pisa un archivo que ya estuviera en la carpeta.
            for (var n = 2; File.Exists(path); n++) path = Path.Combine(folder, $"{baseName} ({n})" + (pdf ? ".pdf" : ".docx"));
            var bytes = IO.MailMerge.Single(Model, records[i]);
            if (pdf) bytes = WriterPdfExport.Export(IO.DocxReader.Read(bytes), new NovaOffice.Core.Modules.PdfExportOptions(), baseName);
            NovaOffice.Core.Storage.AtomicFileWriter.WriteAllBytesAsync(path, bytes).GetAwaiter().GetResult();
        }
        return records.Count;
    }

    public event EventHandler<Footnote>? ShowFootnotesRequested;

    [RelayCommand]
    private void DeleteFootnote(Footnote footnote) => FootnoteController.Delete(Editor.Rtb, Model, footnote);

    [RelayCommand]
    private void Toc()
    {
        Editor.InsertOrUpdateToc(null);
        // Los números de página se calculan con la copia paginada (ya contiene la tabla).
        Editor.InsertOrUpdateToc(PrintService.ComputeHeadingPages(Model));
    }

    [RelayCommand] private void DateTimeNow(string withTime) => Editor.InsertDateTime(withTime == "time");

    // ─────────────────────────────── Comandos: Diseño ───────────────────────────────

    [RelayCommand]
    private void Paper(string kind)
    {
        var ps = Model.PageSetup.Clone();
        ps.Paper = Enum.Parse<PaperKind>(kind);
        ApplyPage(ps);
    }

    [RelayCommand]
    private void Orientation(string value)
    {
        var ps = Model.PageSetup.Clone();
        ps.Orientation = Enum.Parse<PageOrientation>(value);
        ApplyPage(ps);
    }

    [RelayCommand]
    private void Margins(string preset)
    {
        var ps = Model.PageSetup.Clone();
        var (v, h) = preset switch
        {
            "Narrow" => (48.0, 48.0),
            "Moderate" => (96.0, 72.0),
            "Wide" => (96.0, 192.0),
            _ => (96.0, 96.0),
        };
        ps.MarginTop = ps.MarginBottom = v;
        ps.MarginLeft = ps.MarginRight = h;
        ApplyPage(ps);
    }

    [RelayCommand]
    private void Columns(string count)
    {
        var ps = Model.PageSetup.Clone();
        ps.Columns = int.Parse(count, CultureInfo.InvariantCulture);
        ApplyPage(ps);
    }

    [RelayCommand]
    private void PageSetupDialog()
    {
        if (Dialogs.PageSetup(Owner, Model.PageSetup.Clone()) is { } ps) ApplyPage(ps);
    }

    private void ApplyPage(PageSetup ps)
    {
        Editor.SetPageSetup(ps);
        RefreshPage();
    }

    [RelayCommand]
    private void IndentsDialog()
    {
        var p = Editor.Rtb.Selection.Start.Paragraph;
        var current = p is null ? (0.0, 0.0, 0.0) : (Units.DipToCm(p.Margin.Left), Units.DipToCm(p.Margin.Right), Units.DipToCm(p.TextIndent));
        if (Dialogs.Indents(Owner, current) is var (l, r, f)) Editor.SetIndents(l, r, f);
    }

    // ─────────────────────────────── Comandos: Revisar ───────────────────────────────

    [RelayCommand]
    private void NextSpellingIssue()
    {
        if (_proofing.NextIssue() is not var (range, issue))
        {
            Dialogs.Info(Owner, "La revisión ha finalizado. No se encontraron errores.");
            return;
        }
        Editor.Rtb.Selection.Select(range.Start, range.End);
        (range.Start.Paragraph as FrameworkContentElement)?.BringIntoView();
        Editor.Rtb.Focus();
    }

    [RelayCommand]
    private void WordCount()
    {
        var all = Editor.Statistics();
        var pages = PrintService.CountPages(Model);
        var text = $"Páginas: {pages:N0}\nPalabras: {all.Words:N0}\nCaracteres (sin espacios): {all.CharactersNoSpaces:N0}\n" +
                   $"Caracteres (con espacios): {all.Characters:N0}\nPárrafos: {all.Paragraphs:N0}";
        if (!Editor.Rtb.Selection.IsEmpty)
        {
            var sel = Editor.Statistics(selectionOnly: true);
            text += $"\n\nSelección: {sel.Words:N0} palabras, {sel.Characters:N0} caracteres";
        }
        Dialogs.Info(Owner, text, "Contar palabras");
    }

    [RelayCommand] private void AcceptChange(string scope) => Editor.TrackChanges.Accept(scope == "all");
    [RelayCommand] private void RejectChange(string scope) => Editor.TrackChanges.Reject(scope == "all");

    [RelayCommand]
    private void GoToChange(string direction)
    {
        if (!Editor.TrackChanges.GoTo(direction == "next")) Dialogs.Info(Owner, "El documento no tiene cambios marcados.");
    }

    [RelayCommand]
    private void NewComment()
    {
        var comment = Editor.Comments.Add();
        ShowComments = true;
        CommentAdded?.Invoke(this, comment);
    }

    public event EventHandler<DocComment>? CommentAdded;

    [RelayCommand] private void DeleteComment(DocComment comment) => Editor.Comments.Delete(comment);

    [RelayCommand]
    private void DeleteAllComments()
    {
        if (Comments.Count > 0 && Dialogs.Confirm(Owner, $"¿Eliminar los {Comments.Count} comentarios del documento?")) Editor.Comments.DeleteAll();
    }

    [RelayCommand]
    private void GoToComment(string direction)
    {
        if (!Editor.Comments.GoTo(direction == "next")) Dialogs.Info(Owner, "El documento no tiene comentarios.");
        else ShowComments = true;
    }

    [RelayCommand] private void RevealComment(DocComment comment) => Editor.Comments.Reveal(comment);

    // ─────────────────────────────── Comandos: Vista ───────────────────────────────

    [RelayCommand] private void ZoomBy(string delta) => Zoom += double.Parse(delta, CultureInfo.InvariantCulture);
    [RelayCommand] private void ZoomTo(string value) => Zoom = double.Parse(value, CultureInfo.InvariantCulture);

    public event EventHandler? FitWidthRequested;
    [RelayCommand] private void FitWidth() => FitWidthRequested?.Invoke(this, EventArgs.Empty);

    [RelayCommand]
    private void ReadingMode() => new ReadingModeWindow(Model, _document.DisplayName) { Owner = Owner }.Show();

    [RelayCommand]
    private void PrintPreview() => new PrintPreviewWindow(Model, _document.DisplayName) { Owner = Owner }.Show();

    [RelayCommand]
    private void Print() => PrintService.Print(Model, _document.DisplayName, Owner);

    private static Window? Owner => Application.Current?.MainWindow;

    /// <summary>Pestaña «IA»: pide al shell que abra el asistente con una tarea.</summary>
    [RelayCommand]
    private void Assistant(string? action) => NovaOffice.Core.Modules.AssistantRequests.Request(_document, action ?? "panel");
}
