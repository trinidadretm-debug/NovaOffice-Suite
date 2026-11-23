using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using NovaOffice.Calc.Engine;
using NovaOffice.Calc.Engine.Functions;
using NovaOffice.Calc.ViewModels;
using NovaOffice.Proofing;
using NovaOffice.UI.Dialogs;
using static NovaOffice.UI.Dialogs.DialogBuilder;

namespace NovaOffice.Calc.Views;

/// <summary>Diálogos de NovaCalc.</summary>
public static class CalcDialogs
{
    private static IEnumerable<(string? Value, string Label)> ColorItems(bool allowNone) =>
        CalcViewModel.Colors.Where(c => allowNone || c.Hex is not null).Select(c => (c.Hex, c.Name));

    /// <summary>Formato de celdas (Ctrl+1). Devuelve una función que aplica los cambios a cada estilo.</summary>
    public static Func<CellStyle, CellStyle>? FormatCells(Window? owner, CellStyle current)
    {
        var b = new DialogBuilder(owner, "Formato de celdas", 520);
        var presets = NumberFormatter.Presets.Select(p => (p.Code, $"{p.Name}   ({p.Code})")).ToList();
        if (presets.All(p => p.Code != current.NumberFormat)) presets.Insert(0, (current.NumberFormat, $"Personalizado ({current.NumberFormat})"));
        var number = b.Row("Formato de número:", Combo(presets, current.NumberFormat));
        var custom = b.Row("Código personalizado:", Box(current.NumberFormat));
        number.SelectionChanged += (_, _) => custom.Text = number.SelectedValue as string ?? custom.Text;
        var preview = b.Row("Vista previa:", new TextBlock { FontWeight = FontWeights.SemiBold, VerticalAlignment = VerticalAlignment.Center });
        void UpdatePreview() => preview.Text = NumberFormatter.Format(1234.567, custom.Text).Text + "    " + NumberFormatter.Format(46347.0, custom.Text).Text;
        custom.TextChanged += (_, _) => UpdatePreview();
        UpdatePreview();

        var font = b.Row("Fuente:", new ComboBox { ItemsSource = CalcViewModel.FontFamilies, IsEditable = true, Text = current.FontFamily });
        var size = b.Row("Tamaño:", Box(Fmt(current.FontSize)));
        var bold = b.Row("Negrita:", new CheckBox { IsChecked = current.Bold });
        var italic = b.Row("Cursiva:", new CheckBox { IsChecked = current.Italic });
        var fontColor = b.Row("Color de fuente:", Combo(ColorItems(false), current.FontColor));
        var fill = b.Row("Relleno:", Combo(ColorItems(true), current.Fill));
        var halign = b.Row("Alineación horizontal:", Combo(new[] { (HAlign.General, "General"), (HAlign.Left, "Izquierda"), (HAlign.Center, "Centro"), (HAlign.Right, "Derecha") }, current.HAlign));
        var valign = b.Row("Alineación vertical:", Combo(new[] { (VAlign.Top, "Superior"), (VAlign.Center, "Centro"), (VAlign.Bottom, "Inferior") }, current.VAlign));
        var wrap = b.Row("Ajustar texto:", new CheckBox { IsChecked = current.Wrap });
        var borders = b.Row("Bordes:", Combo(new[] { (Borders.None, "Sin bordes"), (Borders.All, "Todos los bordes"), (Borders.Bottom, "Inferior"), (Borders.Top | Borders.Bottom, "Superior e inferior") }, current.Borders));

        if (!b.Show(() =>
            {
                if (Number(size) is not > 0 and < 410) { Error(b.Window, "El tamaño debe estar entre 1 y 409."); return false; }
                return true;
            })) return null;

        var format = string.IsNullOrWhiteSpace(custom.Text) ? "General" : custom.Text;
        var family = string.IsNullOrWhiteSpace(font.Text) ? current.FontFamily : font.Text;
        var fontSize = Number(size)!.Value;
        var isBold = bold.IsChecked == true;
        var isItalic = italic.IsChecked == true;
        var color = fontColor.SelectedValue as string ?? "#000000";
        var fillColor = fill.SelectedValue as string;
        var h = (HAlign)halign.SelectedValue;
        var v = (VAlign)valign.SelectedValue;
        var isWrap = wrap.IsChecked == true;
        var border = (Borders)borders.SelectedValue;
        return s => s with
        {
            NumberFormat = format, FontFamily = family, FontSize = fontSize, Bold = isBold, Italic = isItalic,
            FontColor = color, Fill = fillColor, HAlign = h, VAlign = v, Wrap = isWrap, Borders = border,
        };
    }

    /// <summary>Insertar función: búsqueda por nombre o descripción, por categoría, con sintaxis y ayuda.</summary>
    public static FunctionDef? InsertFunction(Window? owner)
    {
        var b = new DialogBuilder(owner, "Insertar función", 620, 120);
        var search = b.Row("Buscar:", Box());
        var categories = new[] { "Todas" }.Concat(FunctionRegistry.All.Select(f => f.Category).Distinct().OrderBy(c => c)).ToList();
        var category = b.Row("Categoría:", new ComboBox { ItemsSource = categories, SelectedIndex = 0 });
        var list = b.Full(new ListBox { Height = 240, DisplayMemberPath = "Spanish" });
        var help = b.Full(new TextBlock { TextWrapping = TextWrapping.Wrap, MinHeight = 48 });
        b.Note($"{FunctionRegistry.All.Count} funciones disponibles. Puede escribirlas en español (SUMA) o en inglés (SUM).");

        void Filter()
        {
            var term = search.Text.Trim();
            var cat = category.SelectedItem as string;
            list.ItemsSource = FunctionRegistry.All
                .Where(f => cat is null or "Todas" || f.Category == cat)
                .Where(f => term.Length == 0 || f.Spanish.Contains(term, StringComparison.OrdinalIgnoreCase)
                            || f.English.Contains(term, StringComparison.OrdinalIgnoreCase)
                            || f.Description.Contains(term, StringComparison.CurrentCultureIgnoreCase))
                .OrderBy(f => f.Spanish).ToList();
            if (list.Items.Count > 0) list.SelectedIndex = 0;
        }

        search.TextChanged += (_, _) => Filter();
        category.SelectionChanged += (_, _) => Filter();
        list.SelectionChanged += (_, _) =>
            help.Text = list.SelectedItem is FunctionDef f ? $"{f.Syntax}\n{f.Description}  (en inglés: {f.English})" : "";
        list.MouseDoubleClick += (_, _) => { if (list.SelectedItem is not null) b.Window.DialogResult = true; };
        Filter();
        return b.Show(() => list.SelectedItem is not null, "Insertar") ? list.SelectedItem as FunctionDef : null;
    }

    public static (IReadOnlyList<SheetOps.SortKey> Keys, bool Header)? Sort(Window? owner, Worksheet sheet, RangeRef region, bool header)
    {
        var b = new DialogBuilder(owner, "Ordenar", 460);
        var hasHeader = b.Row("Mis datos tienen encabezados:", new CheckBox { IsChecked = header });
        IEnumerable<(int, string)> Columns() => Enumerable.Range(region.Col1, region.Cols).Select(c =>
            (c, hasHeader.IsChecked == true ? $"{SheetOps.DisplayText(sheet, new CellRef(region.Row1, c))} ({CellRef.ColumnName(c)})" : $"Columna {CellRef.ColumnName(c)}"));
        var first = b.Row("Ordenar por:", Combo(Columns(), region.Col1));
        var firstOrder = b.Row("Criterio:", Combo(new[] { (false, "De A a Z / menor a mayor"), (true, "De Z a A / mayor a menor") }, false));
        var second = b.Row("Luego por:", Combo(new[] { (-1, "(ninguno)") }.Concat(Columns()), -1));
        var secondOrder = b.Row("Criterio:", Combo(new[] { (false, "De A a Z / menor a mayor"), (true, "De Z a A / mayor a menor") }, false));
        b.Note($"Rango: {region}");
        if (!b.Show()) return null;
        var keys = new List<SheetOps.SortKey> { new((int)first.SelectedValue, (bool)firstOrder.SelectedValue) };
        if (second.SelectedValue is int s && s >= 0) keys.Add(new SheetOps.SortKey(s, (bool)secondOrder.SelectedValue));
        return (keys, hasHeader.IsChecked == true);
    }

    public static ConditionalFormat? ConditionalFormat(Window? owner, RangeRef range)
    {
        var b = new DialogBuilder(owner, "Formato condicional", 480);
        var kind = b.Row("Resaltar celdas cuyo valor:", Combo(new[]
        {
            (ConditionKind.GreaterThan, "es mayor que"), (ConditionKind.LessThan, "es menor que"), (ConditionKind.Between, "está entre"),
            (ConditionKind.EqualTo, "es igual a"), (ConditionKind.TextContains, "contiene el texto"), (ConditionKind.Duplicate, "está duplicado"),
            (ConditionKind.ColorScale, "escala de color (rojo → verde)"),
        }, ConditionKind.GreaterThan));
        var value1 = b.Row("Valor:", Box("0"));
        var value2 = b.Row("Y (para «entre»):", Box("0"));
        var fill = b.Row("Relleno:", Combo(ColorItems(true), (string?)"#FFC7CE"));
        var font = b.Row("Color de fuente:", Combo(ColorItems(false), "#9C0006"));
        b.Note($"Se aplica a {range}. Las reglas se guardan en el .xlsx y Excel las respeta.");
        if (!b.Show(() =>
            {
                var k = (ConditionKind)kind.SelectedValue;
                if (k is ConditionKind.TextContains or ConditionKind.Duplicate or ConditionKind.ColorScale) return true;
                if (Number(value1) is null || (k == ConditionKind.Between && Number(value2) is null)) { Error(b.Window, "Escriba un número válido."); return false; }
                return true;
            })) return null;
        var kk = (ConditionKind)kind.SelectedValue;
        return new ConditionalFormat(range, kk, Number(value1) ?? 0, Number(value2) ?? 0, kk == ConditionKind.TextContains ? value1.Text : "",
            fill.SelectedValue as string, font.SelectedValue as string);
    }

    /// <summary>Devuelve la nueva validación; Kind = -1 significa "quitar validación".</summary>
    public static DataValidation? DataValidation(Window? owner, RangeRef range, DataValidation? current)
    {
        var b = new DialogBuilder(owner, "Validación de datos", 500);
        var kind = b.Row("Permitir:", Combo(new[]
        {
            ((ValidationKind)(-1), "Cualquier valor (quitar validación)"), (ValidationKind.List, "Lista desplegable"), (ValidationKind.WholeNumber, "Número entero"),
            (ValidationKind.Decimal, "Decimal"), (ValidationKind.Date, "Fecha"), (ValidationKind.TextLength, "Longitud del texto"),
        }, current?.Kind ?? ValidationKind.List));
        var list = b.Row("Opciones de la lista:", Box(current?.ListSource ?? "Pendiente,Pagado,Anulado"));
        var min = b.Row("Mínimo:", Box(current is null || current.Min == double.MinValue ? "" : Fmt(current.Min)));
        var max = b.Row("Máximo:", Box(current is null || current.Max == double.MaxValue ? "" : Fmt(current.Max)));
        var message = b.Row("Mensaje de error:", Box(current?.ErrorMessage ?? "El valor no es válido para esta celda."));
        b.Note("Lista: separe las opciones con comas, o use un rango como =H1:H10. Fechas: escríbalas como dd/mm/aaaa.");
        if (!b.Show()) return null;
        var k = (ValidationKind)kind.SelectedValue;
        double Parse(TextBox box, double fallback)
        {
            if (box.Text.Trim().Length == 0) return fallback;
            if (k == ValidationKind.Date && InputParser.TryParseDate(box.Text, out var serial, out _)) return serial;
            return Number(box) ?? fallback;
        }
        return new DataValidation(range, k, list.Text.Trim(), Parse(min, double.MinValue), Parse(max, double.MaxValue), message.Text);
    }

    public static PivotDefinition? Pivot(Window? owner, Worksheet sheet, RangeRef region, Workbook wb)
    {
        var b = new DialogBuilder(owner, "Crear tabla dinámica", 480);
        var source = b.Row("Rango de origen:", Box(region.ToString()));
        IEnumerable<(int, string)> Fields() => Enumerable.Range(region.Col1, region.Cols)
            .Select(c => (c, SheetOps.DisplayText(sheet, new CellRef(region.Row1, c)) is { Length: > 0 } t ? t : $"Columna {CellRef.ColumnName(c)}"));
        var rows = b.Row("Filas:", Combo(Fields(), region.Col1));
        var cols = b.Row("Columnas (opcional):", Combo(new[] { (-1, "(ninguna)") }.Concat(Fields()), -1));
        var values = b.Row("Valores:", Combo(Fields(), region.Col2));
        var agg = b.Row("Resumir con:", Combo(new[] { (Aggregate.Sum, "Suma"), (Aggregate.Count, "Cuenta"), (Aggregate.Average, "Promedio"), (Aggregate.Max, "Máximo"), (Aggregate.Min, "Mínimo") }, Aggregate.Sum));
        var name = b.Row("Hoja destino:", Box(wb.NextSheetName("Tabla dinámica ")));
        b.Note("Se crea una hoja con el resumen y sus totales. Use «Actualizar» (Datos) cuando cambien los datos de origen.");
        if (!b.Show(() =>
            {
                if (!RangeRef.TryParse(source.Text, out _)) { Error(b.Window, "El rango de origen no es válido."); return false; }
                if (wb.ValidateSheetName(name.Text, null) is { } err) { Error(b.Window, err); return false; }
                return true;
            })) return null;
        return new PivotDefinition(sheet.Name, RangeRef.Parse(source.Text), (int)rows.SelectedValue,
            cols.SelectedValue is int c && c >= 0 ? c : null, (int)values.SelectedValue, (Aggregate)agg.SelectedValue, name.Text.Trim());
    }
}

/// <summary>Revisión ortográfica de las celdas de texto de la hoja activa.</summary>
public sealed class SpellCheckWindow : Window
{
    private readonly CalcViewModel _vm;
    private readonly ProofingService _proofing;
    private readonly List<(CellRef Cell, WordToken Word)> _issues;
    private int _index;
    private readonly TextBlock _context = new() { TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 8), FontSize = 14 };
    private readonly ListBox _suggestions = new() { Height = 140 };

    public SpellCheckWindow(CalcViewModel vm, ProofingService proofing)
    {
        _vm = vm;
        _proofing = proofing;
        Title = "Ortografía";
        Width = 460;
        SizeToContent = SizeToContent.Height;
        ResizeMode = ResizeMode.NoResize;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        ShowInTaskbar = false;
        FontFamily = new FontFamily("Segoe UI");
        FontSize = 13;
        SetResourceReference(BackgroundProperty, "Brush.Window");
        SetResourceReference(ForegroundProperty, "Brush.Text");

        _issues = vm.ActiveSheet.Cells
            .Where(kv => kv.Value.Formula is null && kv.Value.Value is string)
            .OrderBy(kv => kv.Key.Row).ThenBy(kv => kv.Key.Col)
            .SelectMany(kv => TextTokenizer.Words((string)kv.Value.Value!).Where(w => !proofing.IsWordCorrect(w.Text)).Select(w => (kv.Key, w)))
            .ToList();

        var root = new StackPanel { Margin = new Thickness(18) };
        root.Children.Add(_context);
        root.Children.Add(new TextBlock { Text = "Sugerencias:", Margin = new Thickness(0, 0, 0, 4) });
        root.Children.Add(_suggestions);
        var buttons = new WrapPanel { Margin = new Thickness(0, 12, 0, 0) };
        buttons.Children.Add(Button("Cambiar", Change));
        buttons.Children.Add(Button("Omitir", () => Next()));
        buttons.Children.Add(Button("Omitir todo", () => { _proofing.IgnoreAll(Current.Word.Text); Next(); }));
        buttons.Children.Add(Button("Agregar al diccionario", () => { _proofing.AddToDictionary(Current.Word.Text); Next(); }));
        buttons.Children.Add(Button("Cerrar", Close));
        root.Children.Add(buttons);
        Content = root;
        _suggestions.MouseDoubleClick += (_, _) => Change();
        Show(0);
    }

    private (CellRef Cell, WordToken Word) Current => _issues[_index];

    private Button Button(string text, Action action)
    {
        var b = new Button { Content = text, Padding = new Thickness(10, 4, 10, 4), Margin = new Thickness(0, 0, 6, 6) };
        b.Click += (_, _) => action();
        return b;
    }

    private void Show(int index)
    {
        // Saltar palabras que ya se aceptaron (agregadas o ignoradas).
        while (index < _issues.Count && _proofing.IsWordCorrect(_issues[index].Word.Text)) index++;
        _index = index;
        if (_index >= _issues.Count)
        {
            DialogBuilder.Info(this, "La revisión ortográfica ha finalizado.", "Ortografía");
            Close();
            return;
        }
        var (cell, word) = Current;
        _vm.Grid.Select(RangeRef.Single(cell), cell);
        _context.Text = $"Celda {cell}: «{word.Text}» no está en el diccionario.";
        _suggestions.ItemsSource = _proofing.Suggest(word.Text);
        _suggestions.SelectedIndex = _suggestions.Items.Count > 0 ? 0 : -1;
    }

    private void Next() => Show(_index + 1);

    private void Change()
    {
        if (_suggestions.SelectedItem is not string replacement) { Next(); return; }
        var (cell, word) = Current;
        var text = (string?)_vm.ActiveSheet.ValueAt(cell) ?? "";
        if (word.Start + word.Length <= text.Length)
        {
            var updated = text[..word.Start] + replacement + text[(word.Start + word.Length)..];
            _vm.Commit(cell, updated.StartsWith('=') ? "'" + updated : updated);
            var delta = replacement.Length - word.Length;
            for (var i = _index + 1; i < _issues.Count && _issues[i].Cell == cell; i++)
                _issues[i] = (cell, _issues[i].Word with { Start = _issues[i].Word.Start + delta });
        }
        Next();
    }
}
