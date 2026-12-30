using System.Collections.Specialized;
using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using NovaOffice.Writer.Editing;
using NovaOffice.Writer.Model;
using NovaOffice.Writer.ViewModels;

namespace NovaOffice.Writer.Views;

/// <summary>
/// Vista de un documento de NovaWriter. El código subyacente sólo conecta el RichTextBox
/// con los controladores; la lógica vive en EditorController, ProofingController y WriterViewModel.
/// </summary>
public partial class WriterView : UserControl
{
    private readonly WriterDocument _document;
    private readonly EditorController _editor;
    private readonly ProofingController _proofing;
    private readonly AnnotationAdorner _adorner;
    private readonly DispatcherTimer _housekeeping;
    private bool _adornerAttached;

    public WriterView(WriterDocument document)
    {
        InitializeComponent();
        _document = document;
        TextArea.Document = document.Model.Document;
        // WPF le pone 5 px a cada lado al cargar: el texto no quedaba alineado con el encabezado.
        TextArea.Loaded += (_, _) => TextArea.Document.PagePadding = new Thickness(0);

        _editor = new EditorController(TextArea, document.Model, () => document.Services.Settings().UserName);
        _adorner = new AnnotationAdorner(TextArea)
        {
            Highlights = () => document.Model.Comments.Select(c => (c.Start, c.End, c == _editor.Comments.Selected)),
        };
        _proofing = new ProofingController(TextArea, document.Model, document.Services.Proofing, _adorner)
        {
            ExtraMenuItems = BuildExtraMenu,
        };
        // Después de la autocorrección, para que ésta vea cada palabra antes que el control de cambios.
        _editor.TrackChanges.AttachInputHandlers();

        ViewModel = new WriterViewModel(document, _editor, _proofing);
        DataContext = ViewModel;
        StatusBar = new WriterStatusBar { DataContext = ViewModel };
        document.Undo.Attach(TextArea);

        _housekeeping = new DispatcherTimer(DispatcherPriority.Background) { Interval = TimeSpan.FromMilliseconds(700) };
        _housekeeping.Tick += (_, _) =>
        {
            _housekeeping.Stop();
            document.Model.RenumberFootnotes();
            document.Model.PruneComments();
            foreach (var c in document.Model.Comments) c.RefreshQuote();
        };

        TextArea.TextChanged += (_, _) =>
        {
            document.MarkChanged();
            _adorner.InvalidateVisual();
            _housekeeping.Stop();
            _housekeeping.Start();
        };
        TextArea.SizeChanged += (_, _) => _adorner.InvalidateVisual();
        _editor.DocumentPropertiesChanged += (_, _) => document.MarkChanged();
        _editor.Comments.CommentsChanged += (_, _) => _adorner.InvalidateVisual();
        WatchCollection(document.Model.Comments);
        WatchCollection(document.Model.Footnotes);

        ViewModel.CommentAdded += (_, comment) => FocusItemEditor(CommentList, comment);
        ViewModel.ShowFootnotesRequested += (_, footnote) => FocusItemEditor(FootnoteList, footnote);
        ViewModel.FitWidthRequested += (_, _) =>
            ViewModel.Zoom = Math.Max(0.3, (PageScroller.ViewportWidth - 72) / Math.Max(1, ViewModel.PageWidth));
        ViewModel.PropertyChanged += (_, e) =>
        {
            if (e.PropertyName is nameof(WriterViewModel.PageWidth) or nameof(WriterViewModel.Zoom)) _adorner.InvalidateVisual();
        };

        PageScroller.PreviewMouseWheel += OnPreviewMouseWheel;
        // Al recibir el foco, WPF pide mostrar el RichTextBox entero y desplaza la página hasta su
        // borde superior (ocultando el margen). Sólo se atienden las peticiones del cursor (con rectángulo).
        TextArea.RequestBringIntoView += (_, e) =>
        {
            if (ReferenceEquals(e.TargetObject, TextArea) && e.TargetRect.IsEmpty) e.Handled = true;
        };
        Loaded += OnLoaded;
    }

    public WriterViewModel ViewModel { get; }

    /// <summary>Contenido que el shell muestra en su barra de estado.</summary>
    public FrameworkElement StatusBar { get; }

    /// <summary>Confirma ediciones pendientes de cuadros de texto (notas, comentarios) antes de guardar.</summary>
    public void CommitPendingEdits()
    {
        if (Keyboard.FocusedElement is TextBox box)
            box.GetBindingExpression(TextBox.TextProperty)?.UpdateSource();
    }

    private void OnLoaded(object sender, RoutedEventArgs e)
    {
        if (!_adornerAttached && AdornerLayer.GetAdornerLayer(TextArea) is { } layer)
        {
            layer.Add(_adorner);
            _adornerAttached = true;
        }
        if (TextArea.Document.Blocks.FirstBlock is Paragraph first)
            TextArea.Selection.Select(first.ContentStart, first.ContentStart);
        Dispatcher.BeginInvoke(DispatcherPriority.Input, () => TextArea.Focus());
    }

    private void WatchCollection<T>(System.Collections.ObjectModel.ObservableCollection<T> collection) where T : INotifyPropertyChanged
    {
        void Hook(T item) => item.PropertyChanged += OnItemChanged;
        foreach (var item in collection) Hook(item);
        collection.CollectionChanged += (_, e) =>
        {
            if (e.NewItems is not null) foreach (T item in e.NewItems) Hook(item);
            if (e.OldItems is not null) foreach (T item in e.OldItems) item.PropertyChanged -= OnItemChanged;
            if (e.Action != NotifyCollectionChangedAction.Move) _document.MarkChanged();
            _adorner.InvalidateVisual();
        };
    }

    private void OnItemChanged(object? sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName is "Text") _document.MarkChanged();
    }

    private void FocusItemEditor(ItemsControl list, object item)
    {
        Dispatcher.BeginInvoke(DispatcherPriority.Loaded, () =>
        {
            if (list.ItemContainerGenerator.ContainerFromItem(item) is not DependencyObject container) return;
            var box = FindChild<TextBox>(container);
            box?.Focus();
            (box as FrameworkElement)?.BringIntoView();
        });
    }

    private static T? FindChild<T>(DependencyObject parent) where T : DependencyObject
    {
        for (var i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
        {
            var child = VisualTreeHelper.GetChild(parent, i);
            if (child is T match) return match;
            if (FindChild<T>(child) is { } nested) return nested;
        }
        return null;
    }

    private void OnPreviewMouseWheel(object sender, MouseWheelEventArgs e)
    {
        if (!Keyboard.Modifiers.HasFlag(ModifierKeys.Control)) return;
        ViewModel.Zoom += e.Delta > 0 ? 0.1 : -0.1;
        e.Handled = true;
    }

    private void OnHeaderFooterClick(object sender, MouseButtonEventArgs e)
    {
        if (e.ClickCount == 2) ViewModel.HeaderFooterDialogCommand.Execute(null);
    }

    private void OnCloseComments(object sender, RoutedEventArgs e) => ViewModel.ShowComments = false;

    /// <summary>Selector visual de tamaño de tabla (hasta 10 × 8).</summary>
    private void OnTablePicker(object sender, RoutedEventArgs e)
    {
        const int maxRows = 8, maxCols = 10;
        var label = new TextBlock { Text = "Insertar tabla", Margin = new Thickness(4, 0, 0, 6) };
        label.SetResourceReference(TextBlock.ForegroundProperty, "Brush.Text");
        var grid = new UniformGrid { Rows = maxRows, Columns = maxCols };
        var cells = new Border[maxRows, maxCols];
        var popup = new Popup { PlacementTarget = TableButton, Placement = PlacementMode.Bottom, StaysOpen = false, AllowsTransparency = true };

        for (var r = 0; r < maxRows; r++)
        for (var c = 0; c < maxCols; c++)
        {
            var (row, col) = (r, c);
            var cell = new Border { Width = 18, Height = 18, Margin = new Thickness(1), BorderThickness = new Thickness(1), BorderBrush = Brushes.Gray, Background = Brushes.White };
            cell.MouseEnter += (_, _) =>
            {
                label.Text = $"Tabla de {col + 1} × {row + 1}";
                for (var i = 0; i < maxRows; i++)
                for (var j = 0; j < maxCols; j++)
                    cells[i, j].Background = i <= row && j <= col ? new SolidColorBrush(Color.FromRgb(0xC7, 0xD7, 0xF0)) : Brushes.White;
            };
            cell.MouseLeftButtonUp += (_, _) =>
            {
                popup.IsOpen = false;
                _editor.InsertTable(row + 1, col + 1);
            };
            cells[r, c] = cell;
            grid.Children.Add(cell);
        }

        var more = new Button { Content = "Insertar tabla…", Margin = new Thickness(0, 8, 0, 0), Padding = new Thickness(8, 3, 8, 3), HorizontalAlignment = HorizontalAlignment.Left };
        more.Click += (_, _) =>
        {
            popup.IsOpen = false;
            ViewModel.InsertTableCommand.Execute(null);
        };
        var panel = new StackPanel { Margin = new Thickness(10) };
        panel.Children.Add(label);
        panel.Children.Add(grid);
        panel.Children.Add(more);
        var border = new Border { Child = panel, CornerRadius = new CornerRadius(6), BorderThickness = new Thickness(1) };
        border.SetResourceReference(Border.BackgroundProperty, "Brush.Surface");
        border.SetResourceReference(Border.BorderBrushProperty, "Brush.BorderStrong");
        popup.Child = border;
        popup.IsOpen = true;
    }

    /// <summary>Opciones propias de NovaWriter en el menú contextual del texto.</summary>
    private IEnumerable<object> BuildExtraMenu()
    {
        MenuItem Item(string header, ICommand command, object? parameter = null, string? gesture = null) =>
            new() { Header = header, Command = command, CommandParameter = parameter, InputGestureText = gesture ?? "" };

        yield return Item("Nuevo comentario", ViewModel.NewCommentCommand, gesture: "Ctrl+Alt+M");
        yield return Item("Hipervínculo…", ViewModel.HyperlinkCommand, gesture: "Ctrl+K");
        if (ViewModel.OnHyperlink) yield return Item("Quitar hipervínculo", ViewModel.RemoveHyperlinkCommand);
        if (EditorController.SelectedImage(TextArea) is not null) yield return Item("Tamaño de imagen…", ViewModel.ResizeImageCommand);
        if (ViewModel.InTable)
        {
            var table = new MenuItem { Header = "Tabla" };
            table.Items.Add(Item("Insertar fila arriba", ViewModel.TableRowCommand, "above"));
            table.Items.Add(Item("Insertar fila debajo", ViewModel.TableRowCommand, "below"));
            table.Items.Add(Item("Insertar columna a la izquierda", ViewModel.TableColumnCommand, "left"));
            table.Items.Add(Item("Insertar columna a la derecha", ViewModel.TableColumnCommand, "right"));
            table.Items.Add(new Separator());
            table.Items.Add(Item("Eliminar fila", ViewModel.DeleteRowCommand));
            table.Items.Add(Item("Eliminar columna", ViewModel.DeleteColumnCommand));
            table.Items.Add(Item("Eliminar tabla", ViewModel.DeleteTableCommand));
            yield return table;
        }
        if (_editor.TrackChanges.AllChanges().Count > 0)
        {
            yield return Item("Aceptar cambio", ViewModel.AcceptChangeCommand, "one");
            yield return Item("Rechazar cambio", ViewModel.RejectChangeCommand, "one");
        }
        yield return Item("Sangría y espaciado…", ViewModel.IndentsDialogCommand);
    }
}
