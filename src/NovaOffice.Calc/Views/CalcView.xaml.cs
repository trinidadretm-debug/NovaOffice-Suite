using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using NovaOffice.Calc.Engine;
using NovaOffice.Calc.Engine.Formulas;
using NovaOffice.Calc.Engine.Functions;
using NovaOffice.Calc.ViewModels;
using NovaOffice.Proofing;
using NovaOffice.UI.Dialogs;

namespace NovaOffice.Calc.Views;

/// <summary>
/// Vista de un libro de NovaCalc. Conecta la cuadrícula con el editor de celdas, la barra de fórmulas,
/// las barras de desplazamiento y la capa de gráficos; la lógica de datos está en <see cref="CalcViewModel"/>.
/// </summary>
public partial class CalcView : UserControl
{
    private readonly CalcDocument _document;
    private CellRef _editingCell;
    private bool _editingFromFormulaBar;
    private bool _syncingScroll;
    private bool _applyingAutoCorrect;
    private int _refInsertStart = -1;
    private int _refInsertLength;

    public CalcView(CalcDocument document)
    {
        InitializeComponent();
        _document = document;
        ViewModel = new CalcViewModel(document, Sheet);
        DataContext = ViewModel;
        StatusBar = BuildStatusBar();

        Sheet.ViewChanged += (_, _) => { SyncScrollBars(); LayoutCharts(); PositionEditor(); };
        Sheet.BeginEditRequested += (_, initial) => BeginEdit(initial);
        Sheet.CommandRequested += (_, command) => OnGridCommand(command);
        Sheet.FillRequested += (_, e) => ViewModel.FillSeries(e.Source, e.Target);
        Sheet.ResizeCommitted += (_, e) => ViewModel.CommitResize(e.Rows, e.Index, e.Size, e.Original);
        Sheet.AutoFitRequested += (_, e) => ViewModel.AutoFit(e.Rows, e.Index);
        Sheet.FilterButtonClicked += (_, e) => ShowFilterPopup(e.Column);
        Sheet.ListButtonClicked += (_, _) => ShowListDropDown();
        Sheet.ContextRequested += (_, e) => ShowContextMenu(e.Hit);
        Sheet.CanPickReference = CanPickReference;
        Sheet.ReferencePicked += (_, range) => InsertReference(range);
        Sheet.SelectionChanged += (_, _) => { if (!CellEditor.IsVisible) Sheet.ReferenceHighlights = Array.Empty<RangeRef>(); };
        ViewModel.ChartsChanged += (_, _) => LayoutCharts();
        ViewModel.BeginEditWith += (_, text) => BeginEdit(text, keepText: true);
        ViewModel.FindRequested += (_, replace) => ShowFind(replace);
        ViewModel.PropertyChanged += (_, e) => { if (e.PropertyName == nameof(CalcViewModel.ZoomText)) LayoutCharts(); };

        Loaded += (_, _) =>
        {
            SyncScrollBars();
            LayoutCharts();
            Dispatcher.BeginInvoke(DispatcherPriority.Input, () => Sheet.Focus());
        };
    }

    public CalcViewModel ViewModel { get; }
    public FrameworkElement StatusBar { get; }

    public void CommitPendingEdit()
    {
        if (CellEditor.IsVisible) CommitEdit(0, 0);
    }

    // ─────────────────────────────── Barras de desplazamiento ───────────────────────────────

    private void SyncScrollBars()
    {
        _syncingScroll = true;
        VScroll.Maximum = Math.Max(0, Sheet.ExtentHeight - Sheet.ViewportHeight);
        VScroll.ViewportSize = Sheet.ViewportHeight;
        VScroll.LargeChange = Sheet.ViewportHeight;
        VScroll.SmallChange = Worksheet.DefaultRowHeight;
        VScroll.Value = Sheet.ScrollY;
        HScroll.Maximum = Math.Max(0, Sheet.ExtentWidth - Sheet.ViewportWidth);
        HScroll.ViewportSize = Sheet.ViewportWidth;
        HScroll.LargeChange = Sheet.ViewportWidth;
        HScroll.SmallChange = Worksheet.DefaultColumnWidth;
        HScroll.Value = Sheet.ScrollX;
        _syncingScroll = false;
        ViewModel.RefreshZoom();
    }

    private void OnScroll(object sender, ScrollEventArgs e)
    {
        if (_syncingScroll) return;
        Sheet.ScrollTo(HScroll.Value, VScroll.Value);
    }

    // ─────────────────────────────── Edición ───────────────────────────────

    private void BeginEdit(string? initial, bool keepText = false)
    {
        if (CellEditor.IsVisible) return;
        _editingCell = Sheet.Active;
        _editingFromFormulaBar = false;
        var cell = ViewModel.ActiveSheet.Get(_editingCell);
        CellEditor.Text = initial ?? CalcEngine.EditText(cell);
        var style = cell?.Style ?? CellStyle.Default;
        CellEditor.FontFamily = new FontFamily(style.FontFamily);
        CellEditor.FontSize = style.FontSize * 96 / 72 * Sheet.Zoom;
        CellEditor.FontWeight = style.Bold ? FontWeights.Bold : FontWeights.Normal;
        Sheet.IsEditing = true;
        CellEditor.Visibility = Visibility.Visible;
        PositionEditor();
        CellEditor.Focus();
        CellEditor.CaretIndex = CellEditor.Text.Length;
        _refInsertStart = -1;
        UpdateReferenceHighlights();
    }

    private void PositionEditor()
    {
        if (!CellEditor.IsVisible) return;
        var rect = Sheet.CellRect(_editingCell);
        var text = CellEditor.Text;
        var width = Math.Max(rect.Width + 2, Math.Min(600, MeasureText(text) + 24));
        CellEditor.Margin = new Thickness(rect.Left - 1, rect.Top - 1, 0, 0);
        CellEditor.Width = width;
        CellEditor.Height = Math.Max(rect.Height + 2, 22);
    }

    private double MeasureText(string text)
    {
        var ft = new FormattedText(text, System.Globalization.CultureInfo.CurrentCulture, FlowDirection.LeftToRight,
            new Typeface(CellEditor.FontFamily, FontStyles.Normal, CellEditor.FontWeight, FontStretches.Normal), CellEditor.FontSize, Brushes.Black,
            VisualTreeHelper.GetDpi(this).PixelsPerDip);
        return ft.Width;
    }

    /// <summary>Confirma la edición y mueve la celda activa (Entrar abajo, Tab derecha).</summary>
    private bool CommitEdit(int dRow, int dCol)
    {
        var text = _editingFromFormulaBar ? FormulaBar.Text : CellEditor.Text;
        if (text.StartsWith('=')) text = CloseParentheses(text);
        var error = ViewModel.Commit(_editingCell, text);
        if (error is not null)
        {
            DialogBuilder.Error(Window.GetWindow(this), error, "NovaCalc");
            (_editingFromFormulaBar ? FormulaBar : CellEditor).Focus();
            return false;
        }
        EndEdit();
        if (dRow != 0 || dCol != 0) Sheet.MoveWithin(dRow, dCol);
        return true;
    }

    /// <summary>Como Excel: completa los paréntesis que falten al confirmar.</summary>
    private static string CloseParentheses(string text)
    {
        var depth = 0;
        var inString = false;
        foreach (var c in text)
        {
            if (c == '"') inString = !inString;
            else if (!inString && c == '(') depth++;
            else if (!inString && c == ')') depth--;
        }
        return depth > 0 && !inString ? text + new string(')', depth) : text;
    }

    private void CancelEdit()
    {
        EndEdit();
        ViewModel.Refresh();
    }

    private void EndEdit()
    {
        CellEditor.Visibility = Visibility.Collapsed;
        Suggestions.IsOpen = false;
        Sheet.IsEditing = false;
        Sheet.ReferenceHighlights = Array.Empty<RangeRef>();
        _editingFromFormulaBar = false;
        Sheet.InvalidateVisual();
        Sheet.Focus();
    }

    private void OnEditorKeyDown(object sender, KeyEventArgs e)
    {
        if (Suggestions.IsOpen)
        {
            switch (e.Key)
            {
                case Key.Down:
                    SuggestionList.SelectedIndex = Math.Min(SuggestionList.Items.Count - 1, SuggestionList.SelectedIndex + 1);
                    e.Handled = true;
                    return;
                case Key.Up:
                    SuggestionList.SelectedIndex = Math.Max(0, SuggestionList.SelectedIndex - 1);
                    e.Handled = true;
                    return;
                case Key.Tab:
                    AcceptSuggestion();
                    e.Handled = true;
                    return;
                case Key.Escape:
                    Suggestions.IsOpen = false;
                    e.Handled = true;
                    return;
            }
        }
        switch (e.Key)
        {
            case Key.Enter when Keyboard.Modifiers.HasFlag(ModifierKeys.Alt):
                var caret = CellEditor.CaretIndex;
                CellEditor.Text = CellEditor.Text.Insert(caret, "\n");
                CellEditor.CaretIndex = caret + 1;
                e.Handled = true;
                break;
            case Key.Enter:
                CommitEdit(Keyboard.Modifiers.HasFlag(ModifierKeys.Shift) ? -1 : 1, 0);
                e.Handled = true;
                break;
            case Key.Tab:
                CommitEdit(0, Keyboard.Modifiers.HasFlag(ModifierKeys.Shift) ? -1 : 1);
                e.Handled = true;
                break;
            case Key.Escape:
                CancelEdit();
                e.Handled = true;
                break;
            case Key.Up or Key.Down when !CellEditor.Text.StartsWith('='):
                CommitEdit(e.Key == Key.Up ? -1 : 1, 0);
                e.Handled = true;
                break;
        }
    }

    private void OnEditorTextChanged(object sender, TextChangedEventArgs e)
    {
        if (!CellEditor.IsVisible) return;
        PositionEditor();
        _refInsertStart = -1;
        UpdateReferenceHighlights();
        UpdateSuggestions(CellEditor);
        if (!_editingFromFormulaBar) ViewModel.FormulaText = CellEditor.Text;
        AutoCorrect(CellEditor, e);
    }

    // ─────────────────────────────── Autocorrección en celdas de texto ───────────────────────────────

    private void AutoCorrect(TextBox box, TextChangedEventArgs e)
    {
        if (_applyingAutoCorrect || box.Text.StartsWith('=')) return;
        var engine = _document.Services.Proofing.AutoCorrect;
        if (!engine.Options.Enabled) return;
        var change = e.Changes.FirstOrDefault();
        if (change is null || change.AddedLength != 1 || change.RemovedLength > 0) return;
        var ch = box.Text[change.Offset];
        if (!AutoCorrectEngine.IsWordTerminator(ch)) return;
        var before = box.Text[..change.Offset];
        if (ch == ' ' && engine.ShouldSuppressSpace(before))
        {
            Replace(box, change.Offset, 1, "");
            return;
        }
        if (engine.OnWordCompleted(before) is { } fix) Replace(box, fix.Start, fix.Length, fix.Replacement);
    }

    private void Replace(TextBox box, int start, int length, string replacement)
    {
        var caret = box.CaretIndex;
        _applyingAutoCorrect = true;
        try
        {
            box.Select(start, length);
            box.SelectedText = replacement;
            box.CaretIndex = Math.Max(0, caret + replacement.Length - length);
        }
        finally
        {
            _applyingAutoCorrect = false;
        }
    }

    // ─────────────────────────────── Fórmulas: referencias y autocompletado ───────────────────────────────

    /// <summary>Al escribir una fórmula, tras un operador o paréntesis, un clic en la hoja inserta la referencia.</summary>
    private bool CanPickReference()
    {
        if (!CellEditor.IsVisible && !_editingFromFormulaBar) return false;
        var box = _editingFromFormulaBar ? FormulaBar : CellEditor;
        if (!box.Text.StartsWith('=')) return false;
        if (_refInsertStart >= 0) return true;
        var before = box.Text[..box.CaretIndex].TrimEnd();
        return before.Length > 0 && "=(,;+-*/^&<>:".Contains(before[^1]);
    }

    private void InsertReference(RangeRef range)
    {
        var box = _editingFromFormulaBar ? FormulaBar : CellEditor;
        var text = range.IsSingleCell ? range.TopLeft.ToString() : range.ToString();
        if (_refInsertStart < 0)
        {
            _refInsertStart = box.CaretIndex;
            _refInsertLength = 0;
        }
        var start = _refInsertStart;
        box.Text = box.Text.Remove(start, _refInsertLength).Insert(start, text);
        _refInsertStart = start;
        _refInsertLength = text.Length;
        box.CaretIndex = start + text.Length;
        UpdateReferenceHighlights();
        box.Focus();
        // TextChanged reinicia el punto de inserción; se restaura para poder arrastrar un rango.
        _refInsertStart = start;
        _refInsertLength = text.Length;
    }

    private void UpdateReferenceHighlights()
    {
        var box = _editingFromFormulaBar ? FormulaBar : CellEditor;
        var ranges = new List<RangeRef>();
        if (box.Text.StartsWith('=') && FormulaParser.TryParse(CloseParentheses(box.Text), out var node, out _))
        {
            foreach (var n in FormulaTransform.Descendants(node!))
            {
                if (n is RefNode { Sheet: null } r) ranges.Add(RangeRef.Single(r.Cell));
                else if (n is RangeNode { Sheet: null, WholeColumns: false } g) ranges.Add(g.Range);
            }
        }
        Sheet.ReferenceHighlights = ranges;
        Sheet.InvalidateVisual();
    }

    private void UpdateSuggestions(TextBox box)
    {
        var text = box.Text;
        if (!text.StartsWith('=') || box.CaretIndex == 0)
        {
            Suggestions.IsOpen = false;
            return;
        }
        var i = box.CaretIndex;
        var start = i;
        while (start > 1 && (char.IsLetter(text[start - 1]) || text[start - 1] == '.')) start--;
        var word = text[start..i];
        if (word.Length < 1 || !char.IsLetter(word[0]))
        {
            Suggestions.IsOpen = false;
            return;
        }
        var matches = FunctionRegistry.Suggest(word).ToList();
        if (matches.Count == 0 || (matches.Count == 1 && matches[0].Spanish.Equals(word, StringComparison.OrdinalIgnoreCase)))
        {
            Suggestions.IsOpen = false;
            return;
        }
        SuggestionList.ItemsSource = matches;
        SuggestionList.SelectedIndex = 0;
        Suggestions.PlacementTarget = box;
        Suggestions.IsOpen = true;
    }

    private void AcceptSuggestion()
    {
        if (SuggestionList.SelectedItem is not FunctionDef def) return;
        var box = _editingFromFormulaBar ? FormulaBar : CellEditor;
        var i = box.CaretIndex;
        var start = i;
        while (start > 1 && (char.IsLetter(box.Text[start - 1]) || box.Text[start - 1] == '.')) start--;
        box.Text = box.Text[..start] + def.Spanish + "(" + box.Text[i..];
        box.CaretIndex = start + def.Spanish.Length + 1;
        Suggestions.IsOpen = false;
        box.Focus();
    }

    private void OnSuggestionChosen(object sender, MouseButtonEventArgs e) => AcceptSuggestion();

    // ─────────────────────────────── Barra de fórmulas y cuadro de nombres ───────────────────────────────

    private void OnFormulaBarFocus(object sender, KeyboardFocusChangedEventArgs e)
    {
        if (CellEditor.IsVisible) return;
        _editingCell = Sheet.Active;
        _editingFromFormulaBar = true;
        Sheet.IsEditing = true;
    }

    private void OnFormulaBarTextChanged(object sender, TextChangedEventArgs e)
    {
        if (!_editingFromFormulaBar || !FormulaBar.IsKeyboardFocused) return;
        _refInsertStart = -1;
        UpdateReferenceHighlights();
        UpdateSuggestions(FormulaBar);
    }

    private void OnFormulaBarKeyDown(object sender, KeyEventArgs e)
    {
        if (Suggestions.IsOpen && e.Key == Key.Tab) { AcceptSuggestion(); e.Handled = true; return; }
        if (e.Key == Key.Enter) { _editingFromFormulaBar = true; CommitEdit(1, 0); e.Handled = true; }
        else if (e.Key == Key.Escape) { CancelEdit(); e.Handled = true; }
    }

    private void OnNameBoxKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key != Key.Enter) return;
        if (RangeRef.TryParse(NameBoxInput.Text.Trim(), out var range))
        {
            Sheet.Select(range, range.TopLeft);
            Sheet.Focus();
        }
        else if (ViewModel.GoToName(NameBoxInput.Text.Trim())) Sheet.Focus();
        else DialogBuilder.Error(Window.GetWindow(this), "Escriba una referencia (B5 o A1:C20) o un nombre definido.", "NovaCalc");
        e.Handled = true;
    }

    // ─────────────────────────────── Comandos de la cuadrícula ───────────────────────────────

    private void OnGridCommand(string command)
    {
        var vm = ViewModel;
        switch (command)
        {
            case "clear": vm.ClearCommand.Execute("contents"); break;
            case "copy": vm.CopyCommand.Execute(null); break;
            case "cut": vm.CopyCommand.Execute("cut"); break;
            case "paste": vm.PasteCommand.Execute(null); break;
            case "pastevalues": vm.PasteCommand.Execute("values"); break;
            case "filldown": vm.FillCommand.Execute("down"); break;
            case "fillright": vm.FillCommand.Execute("right"); break;
            case "bold": vm.BoldCommand.Execute(null); break;
            case "italic": vm.ItalicCommand.Execute(null); break;
            case "underline": vm.UnderlineCommand.Execute(null); break;
            case "formatcells": vm.FormatCellsCommand.Execute(null); break;
            case "find": ShowFind(false); break;
            case "replace": ShowFind(true); break;
            case "print": vm.PrintCommand.Execute(null); break;
            case "insertrow": vm.InsertRowsCommand.Execute(null); break;
            case "deleterow": vm.DeleteRowsCommand.Execute(null); break;
        }
    }

    private void ShowContextMenu(GridHit hit)
    {
        var vm = ViewModel;
        var menu = new ContextMenu { PlacementTarget = Sheet, Placement = PlacementMode.MousePoint };
        MenuItem Item(string header, System.Windows.Input.ICommand command, object? parameter = null, string gesture = "")
        {
            var item = new MenuItem { Header = header, Command = command, CommandParameter = parameter, InputGestureText = gesture };
            menu.Items.Add(item);
            return item;
        }
        Item("Cortar", vm.CopyCommand, "cut", "Ctrl+X");
        Item("Copiar", vm.CopyCommand, null, "Ctrl+C");
        Item("Pegar", vm.PasteCommand, null, "Ctrl+V");
        Item("Pegar valores", vm.PasteCommand, "values", "Ctrl+Mayús+V");
        menu.Items.Add(new Separator());
        if (hit is GridHit.ColumnHeader or GridHit.ColumnBorder)
        {
            Item("Insertar columnas", vm.InsertColumnsCommand);
            Item("Eliminar columnas", vm.DeleteColumnsCommand);
            Item("Ancho de columna…", vm.ColumnWidthCommand);
        }
        else if (hit is GridHit.RowHeader or GridHit.RowBorder)
        {
            Item("Insertar filas", vm.InsertRowsCommand);
            Item("Eliminar filas", vm.DeleteRowsCommand);
            Item("Alto de fila…", vm.RowHeightCommand);
        }
        else
        {
            Item("Insertar filas", vm.InsertRowsCommand);
            Item("Insertar columnas", vm.InsertColumnsCommand);
            Item("Eliminar filas", vm.DeleteRowsCommand);
        }
        Item("Borrar contenido", vm.ClearCommand, "contents", "Supr");
        menu.Items.Add(new Separator());
        Item("Ordenar de A a Z", vm.SortCommand, "asc");
        Item("Ordenar de Z a A", vm.SortCommand, "desc");
        Item("Filtro", vm.ToggleFilterCommand);
        menu.Items.Add(new Separator());
        Item("Formato de celdas…", vm.FormatCellsCommand, null, "Ctrl+1");
        Item("Combinar o separar celdas", vm.MergeCommand);
        menu.IsOpen = true;
    }

    // ─────────────────────────────── Autofiltro y listas ───────────────────────────────

    private void ShowFilterPopup(int column)
    {
        var sheet = ViewModel.ActiveSheet;
        if (sheet.Filter is not { } filter) return;
        var hidden = filter.HiddenValues.TryGetValue(column, out var h) ? h : new HashSet<string>();
        var values = SheetOps.FilterValues(sheet, column);
        var checks = values.Select(v => new CheckBox { Content = v.Length == 0 ? "(Vacías)" : v, Tag = v, IsChecked = !hidden.Contains(v), Margin = new Thickness(2) }).ToList();

        var panel = new StackPanel { Margin = new Thickness(10), MinWidth = 220 };
        var popup = new Popup { PlacementTarget = Sheet, Placement = PlacementMode.MousePoint, StaysOpen = false, AllowsTransparency = true };
        Button Link(string text, Action action)
        {
            var b = new Button { Content = text, HorizontalContentAlignment = HorizontalAlignment.Left, Padding = new Thickness(6, 3, 6, 3), Margin = new Thickness(0, 0, 0, 2), Background = Brushes.Transparent, BorderThickness = new Thickness(0) };
            b.Click += (_, _) => { popup.IsOpen = false; action(); };
            return b;
        }
        panel.Children.Add(Link("↑  Ordenar de A a Z", () => ViewModel.SortColumn(column, false)));
        panel.Children.Add(Link("↓  Ordenar de Z a A", () => ViewModel.SortColumn(column, true)));
        panel.Children.Add(new Separator());
        var all = new CheckBox { Content = "(Seleccionar todo)", IsChecked = hidden.Count == 0, FontWeight = FontWeights.SemiBold, Margin = new Thickness(2) };
        all.Click += (_, _) => { foreach (var c in checks) c.IsChecked = all.IsChecked; };
        panel.Children.Add(all);
        var list = new StackPanel();
        foreach (var c in checks) list.Children.Add(c);
        panel.Children.Add(new ScrollViewer { Content = list, MaxHeight = 260, VerticalScrollBarVisibility = ScrollBarVisibility.Auto });
        var ok = new Button { Content = "Aceptar", Padding = new Thickness(14, 4, 14, 4), Margin = new Thickness(0, 8, 0, 0), HorizontalAlignment = HorizontalAlignment.Right };
        ok.Click += (_, _) =>
        {
            popup.IsOpen = false;
            ViewModel.ApplyColumnFilter(column, checks.Where(c => c.IsChecked != true).Select(c => (string)c.Tag).ToHashSet());
        };
        panel.Children.Add(ok);
        popup.Child = new Border { Background = Brushes.White, BorderBrush = Brushes.Gray, BorderThickness = new Thickness(1), Child = panel };
        popup.IsOpen = true;
    }

    private void ShowListDropDown()
    {
        var sheet = ViewModel.ActiveSheet;
        if (SheetOps.ValidationAt(sheet, Sheet.Active) is not { Kind: ValidationKind.List } dv) return;
        var menu = new ContextMenu { PlacementTarget = Sheet, Placement = PlacementMode.Relative, HorizontalOffset = Sheet.CellRect(Sheet.Active).Left, VerticalOffset = Sheet.CellRect(Sheet.Active).Bottom };
        foreach (var option in SheetOps.ListOptions(ViewModel.Workbook, sheet, dv))
        {
            var item = new MenuItem { Header = option };
            item.Click += (_, _) => ViewModel.SetListValue(option);
            menu.Items.Add(item);
        }
        menu.IsOpen = true;
    }

    // ─────────────────────────────── Gráficos ───────────────────────────────

    private void LayoutCharts()
    {
        ChartLayer.Children.Clear();
        var sheet = ViewModel.ActiveSheet;
        foreach (var picture in sheet.Pictures)
        {
            var host = BuildPictureHost(picture);
            var p = Sheet.SheetToScreen(picture.Left, picture.Top);
            Canvas.SetLeft(host, p.X);
            Canvas.SetTop(host, p.Y);
            host.Width = picture.Width * Sheet.Zoom;
            host.Height = picture.Height * Sheet.Zoom;
            ChartLayer.Children.Add(host);
        }
        foreach (var chart in sheet.Charts)
        {
            var host = BuildChartHost(chart, sheet);
            var p = Sheet.SheetToScreen(chart.Left, chart.Top);
            Canvas.SetLeft(host, p.X);
            Canvas.SetTop(host, p.Y);
            host.Width = chart.Width * Sheet.Zoom;
            host.Height = chart.Height * Sheet.Zoom;
            ChartLayer.Children.Add(host);
        }
    }

    private readonly System.Runtime.CompilerServices.ConditionalWeakTable<byte[], object> _images = new();

    /// <summary>Imagen de la hoja: se arrastra para moverla; el menú contextual cambia el tamaño o la elimina.</summary>
    private FrameworkElement BuildPictureHost(SheetPicture picture)
    {
        var source = _images.GetValue(picture.Bytes, b => (object?)SheetGrid.LoadImage(b) ?? DBNull.Value) as ImageSource;
        FrameworkElement root = source is not null
            ? new Image { Source = source, Stretch = Stretch.Fill, Cursor = Cursors.SizeAll }
            : new Border
            {
                BorderBrush = Brushes.Gray, BorderThickness = new Thickness(1), Background = Brushes.WhiteSmoke, Cursor = Cursors.SizeAll,
                Child = new TextBlock { Text = picture.Name + "\n(imagen que Windows no puede mostrar; se conserva al guardar)", TextWrapping = TextWrapping.Wrap, Margin = new Thickness(4), Foreground = Brushes.DimGray },
            };
        System.Windows.Automation.AutomationProperties.SetName(root, picture.Name);
        Point start = default;
        root.MouseLeftButtonDown += (_, e) => { start = e.GetPosition(ChartLayer); root.CaptureMouse(); e.Handled = true; };
        root.MouseMove += (_, e) =>
        {
            if (!root.IsMouseCaptured) return;
            var delta = e.GetPosition(ChartLayer) - start;
            var p = Sheet.SheetToScreen(Math.Max(0, picture.Left + delta.X / Sheet.Zoom), Math.Max(0, picture.Top + delta.Y / Sheet.Zoom));
            Canvas.SetLeft(root, p.X);
            Canvas.SetTop(root, p.Y);
        };
        root.MouseLeftButtonUp += (_, e) =>
        {
            if (!root.IsMouseCaptured) return;
            root.ReleaseMouseCapture();
            var delta = (e.GetPosition(ChartLayer) - start) / Sheet.Zoom;
            if (delta.Length >= 1) ViewModel.ReplacePicture(picture, picture with { Left = Math.Max(0, picture.Left + delta.X), Top = Math.Max(0, picture.Top + delta.Y) });
        };
        var menu = new ContextMenu();
        foreach (var (label, factor) in new[] { ("Agrandar", 1.25), ("Reducir", 0.8) })
        {
            var item = new MenuItem { Header = label };
            item.Click += (_, _) => ViewModel.ReplacePicture(picture, picture with { Width = Math.Clamp(picture.Width * factor, 8, 4000), Height = Math.Clamp(picture.Height * factor, 8, 4000) });
            menu.Items.Add(item);
        }
        menu.Items.Add(new Separator());
        var delete = new MenuItem { Header = "Eliminar imagen" };
        delete.Click += (_, _) => ViewModel.ReplacePicture(picture, null);
        menu.Items.Add(delete);
        root.ContextMenu = menu;
        return root;
    }

    private FrameworkElement BuildChartHost(ChartModel chart, Worksheet sheet)
    {
        var view = new ChartView { Model = chart, Sheet = sheet };
        var grip = new Border { Width = 10, Height = 10, Background = new SolidColorBrush(Color.FromRgb(0x21, 0x73, 0x46)), HorizontalAlignment = HorizontalAlignment.Right, VerticalAlignment = VerticalAlignment.Bottom, Cursor = Cursors.SizeNWSE, Visibility = Visibility.Hidden };
        var root = new Grid { Cursor = Cursors.SizeAll, Background = Brushes.Transparent };
        root.Children.Add(view);
        root.Children.Add(grip);
        root.MouseEnter += (_, _) => grip.Visibility = Visibility.Visible;
        root.MouseLeave += (_, _) => grip.Visibility = Visibility.Hidden;

        Point start = default;
        (double Left, double Top, double Width, double Height) original = default;
        var resizing = false;
        root.MouseLeftButtonDown += (_, e) =>
        {
            start = e.GetPosition(ChartLayer);
            original = (chart.Left, chart.Top, chart.Width, chart.Height);
            resizing = e.OriginalSource == grip;
            root.CaptureMouse();
            e.Handled = true;
        };
        root.MouseMove += (_, e) =>
        {
            if (!root.IsMouseCaptured) return;
            var p = e.GetPosition(ChartLayer);
            var dx = (p.X - start.X) / Sheet.Zoom;
            var dy = (p.Y - start.Y) / Sheet.Zoom;
            if (resizing)
            {
                root.Width = Math.Max(160, original.Width + dx) * Sheet.Zoom;
                root.Height = Math.Max(120, original.Height + dy) * Sheet.Zoom;
            }
            else
            {
                Canvas.SetLeft(root, Sheet.SheetToScreen(Math.Max(0, original.Left + dx), 0).X);
                Canvas.SetTop(root, Sheet.SheetToScreen(0, Math.Max(0, original.Top + dy)).Y);
            }
        };
        root.MouseLeftButtonUp += (_, e) =>
        {
            if (!root.IsMouseCaptured) return;
            root.ReleaseMouseCapture();
            var p = e.GetPosition(ChartLayer);
            var dx = (p.X - start.X) / Sheet.Zoom;
            var dy = (p.Y - start.Y) / Sheet.Zoom;
            if (Math.Abs(dx) < 1 && Math.Abs(dy) < 1) return;
            ViewModel.UpdateChart(chart, c =>
            {
                if (resizing) { c.Width = Math.Max(160, original.Width + dx); c.Height = Math.Max(120, original.Height + dy); }
                else { c.Left = Math.Max(0, original.Left + dx); c.Top = Math.Max(0, original.Top + dy); }
            });
        };

        var menu = new ContextMenu();
        var type = new MenuItem { Header = "Cambiar tipo" };
        foreach (var (kind, name) in new[] { (ChartKind.Column, "Columnas"), (ChartKind.Bar, "Barras"), (ChartKind.Line, "Líneas"), (ChartKind.Pie, "Circular"), (ChartKind.Area, "Área"), (ChartKind.Scatter, "Dispersión") })
        {
            var item = new MenuItem { Header = name, IsChecked = chart.Kind == kind };
            item.Click += (_, _) => ViewModel.UpdateChart(chart, c => c.Kind = kind);
            type.Items.Add(item);
        }
        menu.Items.Add(type);
        var title = new MenuItem { Header = "Título…" };
        title.Click += (_, _) =>
        {
            if (DialogBuilder.Prompt(Window.GetWindow(this), "Título del gráfico", "Título:", chart.Title) is { } t) ViewModel.UpdateChart(chart, c => c.Title = t);
        };
        menu.Items.Add(title);
        var data = new MenuItem { Header = "Rango de datos…" };
        data.Click += (_, _) =>
        {
            if (DialogBuilder.Prompt(Window.GetWindow(this), "Datos del gráfico", "Rango (por ejemplo A1:B10):", chart.Data.ToString()) is { } r && RangeRef.TryParse(r, out var range))
                ViewModel.UpdateChart(chart, c => c.Data = range);
        };
        menu.Items.Add(data);
        var legend = new MenuItem { Header = "Mostrar leyenda", IsChecked = chart.ShowLegend };
        legend.Click += (_, _) => ViewModel.UpdateChart(chart, c => c.ShowLegend = !c.ShowLegend);
        menu.Items.Add(legend);
        menu.Items.Add(new Separator());
        var delete = new MenuItem { Header = "Eliminar gráfico" };
        delete.Click += (_, _) => ViewModel.DeleteChart(chart);
        menu.Items.Add(delete);
        root.ContextMenu = menu;
        return root;
    }

    // ─────────────────────────────── Buscar ───────────────────────────────

    private void ShowFind(bool replace)
    {
        var b = new DialogBuilder(Window.GetWindow(this), replace ? "Buscar y reemplazar" : "Buscar", 440, 120);
        var find = b.Row("Buscar:", DialogBuilder.Box());
        var with = replace ? b.Row("Reemplazar con:", DialogBuilder.Box()) : null;
        var matchCase = b.Row("", new CheckBox { Content = "Coincidir mayúsculas y minúsculas" });
        b.Note(replace ? "«Reemplazar todo» actúa en la hoja activa y se deshace con Ctrl+Z." : "Busca en el texto mostrado de las celdas de la hoja activa.");
        if (!b.Show(okText: replace ? "Reemplazar todo" : "Buscar siguiente") || find.Text.Length == 0) return;
        if (replace)
        {
            var count = ViewModel.ReplaceAll(find.Text, with!.Text, matchCase.IsChecked == true);
            DialogBuilder.Info(Window.GetWindow(this), count == 0 ? $"No se encontró «{find.Text}»." : $"Se hicieron {count} reemplazos.", "NovaCalc");
        }
        else if (!ViewModel.FindNext(find.Text, matchCase.IsChecked == true))
            DialogBuilder.Info(Window.GetWindow(this), $"No se encontró «{find.Text}».", "NovaCalc");
    }

    private void OnSheetTabDoubleClick(object sender, MouseButtonEventArgs e)
    {
        if (sender is FrameworkElement { DataContext: SheetTab tab }) ViewModel.RenameSheetCommand.Execute(tab);
    }

    // ─────────────────────────────── Barra de estado ───────────────────────────────

    private FrameworkElement BuildStatusBar()
    {
        var panel = new StackPanel { Orientation = Orientation.Horizontal, DataContext = ViewModel };
        var summary = new TextBlock { Foreground = Brushes.White, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(8, 0, 12, 0) };
        summary.SetBinding(TextBlock.TextProperty, nameof(CalcViewModel.StatusSummary));
        panel.Children.Add(summary);

        ToggleButton Toggle(string text, string path)
        {
            var t = new ToggleButton { Content = text, Foreground = Brushes.White, Background = Brushes.Transparent, BorderThickness = new Thickness(0), Padding = new Thickness(8, 1, 8, 1), Cursor = Cursors.Hand, FocusVisualStyle = null };
            t.SetBinding(ToggleButton.IsCheckedProperty, new System.Windows.Data.Binding(path) { Mode = System.Windows.Data.BindingMode.TwoWay });
            t.Template = StatusTemplate();
            return t;
        }
        panel.Children.Add(Toggle("ABC✓ Ortografía", nameof(CalcViewModel.SpellEnabled)));
        panel.Children.Add(Toggle("Autocorrección", nameof(CalcViewModel.AutoCorrectEnabled)));

        var zoom = new TextBlock { Foreground = Brushes.White, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(10, 0, 4, 0) };
        zoom.SetBinding(TextBlock.TextProperty, nameof(CalcViewModel.ZoomText));
        var slider = new Slider { Width = 90, Minimum = 0.25, Maximum = 4, Value = 1, VerticalAlignment = VerticalAlignment.Center, Focusable = false, IsMoveToPointEnabled = true };
        slider.ValueChanged += (_, e) => { if (Math.Abs(e.NewValue - Sheet.Zoom) > 0.01) { Sheet.SetZoom(e.NewValue); ViewModel.RefreshZoom(); } };
        Sheet.ViewChanged += (_, _) => { if (Math.Abs(slider.Value - Sheet.Zoom) > 0.01) slider.Value = Sheet.Zoom; };
        panel.Children.Add(slider);
        panel.Children.Add(zoom);
        return panel;
    }

    private static ControlTemplate StatusTemplate()
    {
        var template = new ControlTemplate(typeof(ToggleButton));
        var border = new FrameworkElementFactory(typeof(Border));
        border.SetValue(Border.PaddingProperty, new Thickness(8, 1, 8, 1));
        border.SetValue(Border.CornerRadiusProperty, new CornerRadius(3));
        border.SetValue(Border.BackgroundProperty, Brushes.Transparent);
        var content = new FrameworkElementFactory(typeof(ContentPresenter));
        content.SetValue(ContentPresenter.VerticalAlignmentProperty, VerticalAlignment.Center);
        border.AppendChild(content);
        template.VisualTree = border;
        var off = new Trigger { Property = ToggleButton.IsCheckedProperty, Value = false };
        off.Setters.Add(new Setter(UIElement.OpacityProperty, 0.55));
        template.Triggers.Add(off);
        return template;
    }
}
