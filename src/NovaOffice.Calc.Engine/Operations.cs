using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using NovaOffice.Calc.Engine.Formulas;
using NovaOffice.Calc.Engine.Functions;

namespace NovaOffice.Calc.Engine;

/// <summary>Operaciones de edición sobre hojas. Cada una deja el libro recalculado.</summary>
public static partial class SheetOps
{
    // ─────────────────────────────── Filas y columnas ───────────────────────────────

    /// <summary>Inserta (count &gt; 0) o elimina (count &lt; 0) filas o columnas a partir de <paramref name="index"/>.</summary>
    public static void ShiftStructure(Workbook wb, Worksheet sheet, bool rows, int index, int count)
    {
        if (count == 0) return;
        var moved = new Dictionary<long, Cell>();
        foreach (var (cell, c) in sheet.Cells.ToList())
        {
            var v = rows ? cell.Row : cell.Col;
            int nv;
            if (count > 0) nv = v >= index ? v + count : v;
            else
            {
                if (v >= index && v < index - count) continue; // eliminada
                nv = v >= index - count ? v + count : v;
            }
            var target = rows ? cell with { Row = nv } : cell with { Col = nv };
            if (target.IsValid) moved[target.Key] = c;
        }
        sheet.ReplaceCells(moved);

        // Fórmulas, nombres y validaciones de todas las hojas que apuntan a esta.
        TransformFormulas(wb, sheet.Name, (node, host) => FormulaTransform.AdjustStructure(node, host, sheet.Name, rows, index, count));
        for (var i = 0; i < wb.Pivots.Count; i++)
        {
            var p = wb.Pivots[i];
            if (!string.Equals(p.SourceSheet, sheet.Name, StringComparison.OrdinalIgnoreCase) || AdjustRange(p.Source, rows, index, count) is not { } moved2) continue;
            // Los campos son columnas de la hoja: se desplazan con ella (si se elimina el campo, queda la primera columna).
            int Field(int col) => rows ? col : AdjustRange(new RangeRef(0, col, 0, col), false, index, count)?.Col1 ?? moved2.Col1;
            wb.Pivots[i] = p with { Source = moved2, RowField = Field(p.RowField), ColumnField = p.ColumnField is int cf ? Field(cf) : null, ValueField = Field(p.ValueField) };
        }
        if (sheet.PrintArea is { } area) sheet.PrintArea = AdjustRange(area, rows, index, count);

        ShiftSizes(rows ? sheet.RowHeights : sheet.ColumnWidths, index, count);
        RangeRef? Adjust(RangeRef r) => AdjustRange(r, rows, index, count);
        var merges = sheet.Merges.Select(Adjust).Where(m => m is { IsSingleCell: false }).Select(m => m!.Value).ToList();
        sheet.Merges.Clear();
        sheet.Merges.AddRange(merges);
        var cfs = sheet.ConditionalFormats.Select(cf => (cf, r: Adjust(cf.Range))).Where(x => x.r is not null).Select(x => x.cf with { Range = x.r!.Value }).ToList();
        sheet.ConditionalFormats.Clear();
        sheet.ConditionalFormats.AddRange(cfs);
        var dvs = sheet.Validations.Select(dv => (dv, r: Adjust(dv.Range))).Where(x => x.r is not null).Select(x => x.dv with { Range = x.r!.Value }).ToList();
        sheet.Validations.Clear();
        sheet.Validations.AddRange(dvs);
        foreach (var chart in sheet.Charts)
            if (Adjust(chart.Data) is { } r) chart.Data = r;
        foreach (var owner in wb.Sheets)
        {
            var sparks = owner.Sparklines.Select(k =>
            {
                RangeRef? cell = owner == sheet ? Adjust(RangeRef.Single(k.Cell)) : RangeRef.Single(k.Cell);
                RangeRef? data = string.Equals(k.DataSheet ?? owner.Name, sheet.Name, StringComparison.OrdinalIgnoreCase) ? Adjust(k.Data) : k.Data;
                return cell is { } at && data is { } d ? k with { Cell = at.TopLeft, Data = d } : null;
            }).OfType<Sparkline>().ToList();
            owner.Sparklines.Clear();
            owner.Sparklines.AddRange(sparks);
        }
        if (sheet.Filter is not null)
        {
            var r = Adjust(sheet.Filter.Range);
            if (r is null) sheet.Filter = null;
            else sheet.Filter.Range = r.Value;
        }
        if (rows)
        {
            var hidden = sheet.HiddenRows.Select(h => count > 0 ? (h >= index ? h + count : h) : h >= index - count ? h + count : h < index ? h : -1).Where(h => h >= 0).ToList();
            sheet.HiddenRows.Clear();
            foreach (var h in hidden) sheet.HiddenRows.Add(h);
        }
        wb.Engine.RecalculateAll();
    }

    private static void ShiftSizes(Dictionary<int, double> sizes, int index, int count)
    {
        var copy = sizes.ToList();
        sizes.Clear();
        foreach (var (k, v) in copy)
        {
            if (count < 0 && k >= index && k < index - count) continue;
            sizes[k >= index ? Math.Max(index, k + count) : k] = v;
        }
    }

    private static RangeRef? AdjustRange(RangeRef r, bool rows, int index, int count)
    {
        int a = rows ? r.Row1 : r.Col1, b = rows ? r.Row2 : r.Col2;
        if (count > 0)
        {
            if (a >= index) a += count;
            if (b >= index) b += count;
        }
        else
        {
            var end = index - count;
            if (a >= index && b < end) return null;
            a = a < index ? a : a < end ? index : a + count;
            b = b < index ? b : b < end ? index - 1 : b + count;
            if (b < a) return null;
        }
        return rows ? new RangeRef(a, r.Col1, b, r.Col2) : new RangeRef(r.Row1, a, r.Row2, b);
    }

    // ─────────────────────────────── Hojas ───────────────────────────────

    public static void RenameSheet(Workbook wb, Worksheet sheet, string newName)
    {
        var old = sheet.Name;
        TransformFormulas(wb, old, (node, _) => FormulaTransform.RenameSheet(node, old, newName));
        sheet.Name = newName;
        bool IsOld(string? name) => string.Equals(name, old, StringComparison.OrdinalIgnoreCase);
        for (var i = 0; i < wb.Names.Count; i++)
            if (IsOld(wb.Names[i].Sheet)) wb.Names[i] = wb.Names[i] with { Sheet = newName };
        for (var i = 0; i < wb.Pivots.Count; i++)
            wb.Pivots[i] = wb.Pivots[i] with
            {
                SourceSheet = IsOld(wb.Pivots[i].SourceSheet) ? newName : wb.Pivots[i].SourceSheet,
                TargetSheet = IsOld(wb.Pivots[i].TargetSheet) ? newName : wb.Pivots[i].TargetSheet,
            };
        foreach (var s in wb.Sheets)
            for (var i = 0; i < s.Sparklines.Count; i++)
                if (IsOld(s.Sparklines[i].DataSheet)) s.Sparklines[i] = s.Sparklines[i] with { DataSheet = newName };
        wb.Engine.RecalculateAll();
    }

    /// <summary>
    /// Aplica un cambio a todas las fórmulas del libro: celdas, nombres definidos y límites o listas de validación.
    /// Las fórmulas que no se saben interpretar y dependen de la hoja cambiada quedan como su último valor.
    /// </summary>
    private static void TransformFormulas(Workbook wb, string changedSheet, Func<Node, string, Node> change)
    {
        string? Text(string? formula, string host, bool equals)
        {
            var body = equals ? formula?.TrimStart('=') : formula;
            if (string.IsNullOrEmpty(body) || !FormulaParser.TryParse(body, out var node, out _)) return formula;
            return (equals ? "=" : "") + FormulaPrinter.PrintForFile(change(node!, host));
        }
        foreach (var s in wb.Sheets)
        {
            foreach (var (_, c) in s.Cells)
            {
                if (c.Formula is RawNode raw)
                {
                    if (string.Equals(s.Name, changedSheet, StringComparison.OrdinalIgnoreCase) || raw.Text.Contains(changedSheet, StringComparison.OrdinalIgnoreCase)) c.Formula = null;
                }
                else if (c.Formula is not null) c.Formula = change(c.Formula, s.Name);
            }
            for (var i = 0; i < s.Validations.Count; i++)
            {
                var dv = s.Validations[i];
                s.Validations[i] = dv with
                {
                    ListSource = dv.ListSource.StartsWith('=') ? Text(dv.ListSource, s.Name, true)! : dv.ListSource,
                    MinFormula = Text(dv.MinFormula, s.Name, false), MaxFormula = Text(dv.MaxFormula, s.Name, false),
                };
            }
        }
        for (var i = 0; i < wb.Names.Count; i++) wb.Names[i] = wb.Names[i] with { Formula = change(wb.Names[i].Formula, wb.Names[i].Sheet ?? "") };
    }

    public static void DeleteSheet(Workbook wb, Worksheet sheet)
    {
        if (wb.Sheets.Count <= 1) throw new InvalidOperationException("El libro debe tener al menos una hoja.");
        wb.Sheets.Remove(sheet);
        TransformFormulas(wb, sheet.Name, (node, _) => FormulaTransform.RemoveSheet(node, sheet.Name));
        wb.Names.RemoveAll(n => string.Equals(n.Sheet, sheet.Name, StringComparison.OrdinalIgnoreCase));
        wb.RawNames.RemoveAll(n => n.Sheet == sheet);
        wb.Pivots.RemoveAll(p => string.Equals(p.TargetSheet, sheet.Name, StringComparison.OrdinalIgnoreCase));
        wb.Engine.RecalculateAll();
    }

    // ─────────────────────────────── Copiar, pegar, rellenar ───────────────────────────────

    /// <summary>Bloque copiado: celdas relativas al origen, para pegar con fórmulas ajustadas.</summary>
    public sealed record Clip(int Rows, int Cols, Dictionary<(int R, int C), Cell> Cells, RangeRef Source, bool Cut);

    public static Clip Copy(Worksheet sheet, RangeRef range, bool cut = false)
    {
        var cells = new Dictionary<(int, int), Cell>();
        foreach (var c in range.Cells())
            if (sheet.Get(c) is { } cell)
            {
                var copy = cell.Clone();
                copy.SpillOwner = null;
                cells[(c.Row - range.Row1, c.Col - range.Col1)] = copy;
            }
        return new Clip(range.Rows, range.Cols, cells, range, cut);
    }

    public enum PasteMode { All, Values, Formats, Formulas }

    /// <summary>Pega el bloque (repitiéndolo si el destino es múltiplo del tamaño). Devuelve el rango pegado.</summary>
    public static RangeRef Paste(Workbook wb, Worksheet sheet, Clip clip, RangeRef target, PasteMode mode = PasteMode.All, Worksheet? sourceSheet = null)
    {
        var repeatRows = !clip.Cut && target.Rows % clip.Rows == 0 ? target.Rows / clip.Rows : 1;
        var repeatCols = !clip.Cut && target.Cols % clip.Cols == 0 ? target.Cols / clip.Cols : 1;
        var dest = new RangeRef(target.Row1, target.Col1, target.Row1 + clip.Rows * repeatRows - 1, target.Col1 + clip.Cols * repeatCols - 1);

        if (clip.Cut && sourceSheet is not null)
            foreach (var c in clip.Source.Cells())
                if (!dest.Contains(c) || sourceSheet != sheet) sourceSheet.Remove(c);

        // Cortar y pegar mueve las celdas: lo que apuntaba a ellas (y ellas mismas) sigue apuntando al mismo dato.
        var moves = clip.Cut && sourceSheet is not null && mode == PasteMode.All;
        int dRow = dest.Row1 - clip.Source.Row1, dCol = dest.Col1 - clip.Source.Col1;
        Node Moved(Node node, string origin, string host) =>
            FormulaTransform.MoveRefs(node, origin, host, sourceSheet!.Name, clip.Source, sheet.Name, dRow, dCol);
        if (moves)
        {
            foreach (var s in wb.Sheets)
            foreach (var (_, c) in s.Cells)
                if (c.Formula is not (null or RawNode)) c.Formula = Moved(c.Formula, s.Name, s.Name);
            for (var i = 0; i < wb.Names.Count; i++) wb.Names[i] = wb.Names[i] with { Formula = Moved(wb.Names[i].Formula, wb.Names[i].Sheet ?? "", wb.Names[i].Sheet ?? "") };
        }

        for (var rr = 0; rr < repeatRows; rr++)
        for (var cc = 0; cc < repeatCols; cc++)
        for (var r = 0; r < clip.Rows; r++)
        for (var c = 0; c < clip.Cols; c++)
        {
            var at = new CellRef(dest.Row1 + rr * clip.Rows + r, dest.Col1 + cc * clip.Cols + c);
            if (!at.IsValid) continue;
            clip.Cells.TryGetValue((r, c), out var src);
            var existing = sheet.Get(at);
            var cell = existing?.Clone() ?? new Cell();
            if (mode != PasteMode.Formats)
            {
                cell.SpillOwner = null;
                cell.Array = mode != PasteMode.Values && src?.Array == true;
            }
            switch (mode)
            {
                case PasteMode.Formats:
                    cell.Style = src?.Style ?? CellStyle.Default;
                    break;
                case PasteMode.Values:
                    cell.Formula = null;
                    cell.Value = src?.Value;
                    break;
                default:
                    if (mode == PasteMode.All) cell.Style = src?.Style ?? CellStyle.Default;
                    cell.Value = src?.Value;
                    cell.Formula = src?.Formula is null or RawNode ? null
                        : moves ? Moved(src.Formula, sourceSheet!.Name, sheet.Name)
                        : clip.Cut ? src.Formula
                        : FormulaTransform.Shift(src.Formula, at.Row - (clip.Source.Row1 + r), at.Col - (clip.Source.Col1 + c));
                    break;
            }
            sheet.Set(at, cell);
        }
        wb.Engine.RecalculateAll();
        return dest;
    }

    /// <summary>Rellena hacia abajo/derecha (Ctrl+D / Ctrl+R) copiando la primera fila/columna.</summary>
    public static void FillFromEdge(Workbook wb, Worksheet sheet, RangeRef range, bool down)
    {
        var source = down ? new RangeRef(range.Row1, range.Col1, range.Row1, range.Col2) : new RangeRef(range.Row1, range.Col1, range.Row2, range.Col1);
        var clip = Copy(sheet, source);
        Paste(wb, sheet, clip, range);
    }

    /// <summary>
    /// Arrastre del controlador de relleno: continúa series numéricas (1, 2, 3… o 5, 10, 15…), fechas, días y meses
    /// en español y textos con número final ("Item 1" → "Item 2"); el resto se copia con fórmulas ajustadas.
    /// </summary>
    public static void FillSeries(Workbook wb, Worksheet sheet, RangeRef source, RangeRef target)
    {
        var vertical = target.Cols == source.Cols && target.Col1 == source.Col1;
        var lines = vertical ? source.Cols : source.Rows;
        for (var line = 0; line < lines; line++)
        {
            var srcCells = vertical
                ? Enumerable.Range(source.Row1, source.Rows).Select(r => new CellRef(r, source.Col1 + line)).ToList()
                : Enumerable.Range(source.Col1, source.Cols).Select(c => new CellRef(source.Row1 + line, c)).ToList();
            var forward = vertical ? target.Row2 > source.Row2 : target.Col2 > source.Col2;
            var destCells = vertical
                ? (forward ? Enumerable.Range(source.Row2 + 1, target.Row2 - source.Row2) : Enumerable.Range(target.Row1, source.Row1 - target.Row1).Reverse())
                    .Select(r => new CellRef(r, source.Col1 + line)).ToList()
                : (forward ? Enumerable.Range(source.Col2 + 1, target.Col2 - source.Col2) : Enumerable.Range(target.Col1, source.Col1 - target.Col1).Reverse())
                    .Select(c => new CellRef(source.Row1 + line, c)).ToList();
            if (!forward) srcCells.Reverse();

            var cells = srcCells.Select(c => sheet.Get(c)).ToList();
            var generator = SeriesGenerator(cells);
            for (var i = 0; i < destCells.Count; i++)
            {
                var src = cells[i % cells.Count];
                var srcRef = srcCells[i % cells.Count];
                var dest = destCells[i];
                var cell = new Cell { Style = src?.Style ?? CellStyle.Default };
                if (src?.Formula is not (null or RawNode))
                    cell.Formula = FormulaTransform.Shift(src.Formula, dest.Row - srcRef.Row, dest.Col - srcRef.Col);
                else cell.Value = generator is null ? src?.Value : generator(i);
                sheet.Set(dest, cell);
            }
        }
        wb.Engine.RecalculateAll();
    }

    private static readonly string[] MonthNames = CultureInfo.GetCultureInfo("es-DO").DateTimeFormat.MonthNames.Take(12).ToArray();
    private static readonly string[] DayNames = CultureInfo.GetCultureInfo("es-DO").DateTimeFormat.DayNames;

    private static Func<int, object?>? SeriesGenerator(List<Cell?> cells)
    {
        if (cells.Any(c => c?.Formula is not null) || cells.Count == 0) return null;
        var values = cells.Select(c => c?.Value).ToList();

        if (values.All(v => v is double))
        {
            var nums = values.Cast<double>().ToList();
            if (nums.Count == 1) return i => nums[0] + (i + 1);
            var step = (nums[^1] - nums[0]) / (nums.Count - 1);
            return i => nums[^1] + step * (i + 1);
        }

        if (values.All(v => v is string))
        {
            var texts = values.Cast<string>().ToList();
            foreach (var list in new[] { MonthNames, DayNames })
            {
                var idx = texts.Select(t => Array.FindIndex(list, n => n.Equals(t, StringComparison.CurrentCultureIgnoreCase))).ToList();
                if (idx.All(x => x >= 0))
                {
                    var step = idx.Count > 1 ? idx[1] - idx[0] : 1;
                    var upper = texts[0].Length > 0 && char.IsUpper(texts[0][0]);
                    return i =>
                    {
                        var name = list[((idx[^1] + step * (i + 1)) % list.Length + list.Length) % list.Length];
                        return upper ? char.ToUpper(name[0]) + name[1..] : name;
                    };
                }
            }

            var matches = texts.Select(t => TrailingNumber().Match(t)).ToList();
            if (matches.All(m => m.Success) && matches.Select(m => m.Groups[1].Value).Distinct().Count() == 1)
            {
                var prefix = matches[0].Groups[1].Value;
                var nums = matches.Select(m => long.Parse(m.Groups[2].Value)).ToList();
                var step = nums.Count > 1 ? nums[^1] - nums[^2] : 1;
                var width = matches[0].Groups[2].Value.Length;
                return i => prefix + (nums[^1] + step * (i + 1)).ToString(new string('0', width));
            }
        }
        return null;
    }

    [GeneratedRegex(@"^(.*?)(\d+)$")]
    private static partial Regex TrailingNumber();

    // ─────────────────────────────── Ordenar y filtrar ───────────────────────────────

    public sealed record SortKey(int Column, bool Descending);

    /// <summary>Ordena las filas del rango (sin la primera si tiene encabezados). Las fórmulas se mueven con su fila.</summary>
    public static void Sort(Workbook wb, Worksheet sheet, RangeRef range, IReadOnlyList<SortKey> keys, bool hasHeader)
    {
        var first = hasHeader ? range.Row1 + 1 : range.Row1;
        if (first > range.Row2) return;
        var rows = Enumerable.Range(first, range.Row2 - first + 1)
            .Select(r => (Row: r, Cells: Enumerable.Range(range.Col1, range.Cols).Select(c => sheet.Get(new CellRef(r, c))?.Clone()).ToArray()))
            .ToList();

        var ordered = rows.OrderBy(r => 0);
        foreach (var key in keys)
        {
            var k = key;
            Func<(int Row, Cell?[] Cells), object?> selector = r => r.Cells[k.Column - range.Col1]?.Value;
            var comparer = Comparer<object?>.Create((a, b) =>
            {
                // Los vacíos siempre al final.
                if (a is null && b is null) return 0;
                if (a is null) return k.Descending ? -1 : 1;
                if (b is null) return k.Descending ? 1 : -1;
                return V.Compare(a, b);
            });
            ordered = k.Descending ? ordered.ThenByDescending(selector, comparer) : ordered.ThenBy(selector, comparer);
        }

        var sorted = ordered.ToList();
        for (var i = 0; i < sorted.Count; i++)
        {
            var targetRow = first + i;
            var sourceRow = sorted[i].Row;
            for (var c = 0; c < range.Cols; c++)
            {
                var cell = sorted[i].Cells[c];
                if (cell?.Formula is not null) cell.Formula = FormulaTransform.Shift(cell.Formula, targetRow - sourceRow, 0);
                sheet.Set(new CellRef(targetRow, range.Col1 + c), cell);
            }
        }
        wb.Engine.RecalculateAll();
    }

    /// <summary>Valores distintos de una columna del autofiltro (texto mostrado).</summary>
    public static IReadOnlyList<string> FilterValues(Worksheet sheet, int col)
    {
        if (sheet.Filter is not { } f) return Array.Empty<string>();
        return Enumerable.Range(f.Range.Row1 + 1, f.Range.Rows - 1)
            .Select(r => DisplayText(sheet, new CellRef(r, col)))
            .Distinct().OrderBy(t => t, StringComparer.CurrentCultureIgnoreCase).ToList();
    }

    /// <summary>Oculta las filas cuyo valor está en la lista de ocultos de alguna columna.</summary>
    /// <summary>
    /// Oculta las filas que no pasan el filtro (sólo toca las del rango filtrado). Con <paramref name="wb"/> recalcula,
    /// porque SUBTOTALES depende de qué filas se ven.
    /// </summary>
    public static void ApplyFilter(Worksheet sheet, Workbook? wb = null)
    {
        if (sheet.Filter is { } filter) sheet.HiddenRows.RemoveWhere(r => r > filter.Range.Row1 && r <= filter.Range.Row2);
        HideFiltered(sheet);
        wb?.Engine.RecalculateAll();
    }

    private static void HideFiltered(Worksheet sheet)
    {
        if (sheet.Filter is not { } f) return;
        for (var r = f.Range.Row1 + 1; r <= f.Range.Row2; r++)
        {
            foreach (var (col, hidden) in f.HiddenValues)
            {
                if (hidden.Contains(DisplayText(sheet, new CellRef(r, col))))
                {
                    sheet.HiddenRows.Add(r);
                    break;
                }
            }
        }
    }

    public static string DisplayText(Worksheet sheet, CellRef c)
    {
        var cell = sheet.Get(c);
        return cell is null ? "" : NumberFormatter.Format(cell.Value, cell.Style.NumberFormat).Text;
    }

    /// <summary>Extiende el rango hasta la región de datos contigua (como Ctrl+Mayús+*).</summary>
    public static RangeRef CurrentRegion(Worksheet sheet, CellRef start)
    {
        var r = RangeRef.Single(start);
        bool grew;
        do
        {
            grew = false;
            var candidate = new RangeRef(Math.Max(0, r.Row1 - 1), Math.Max(0, r.Col1 - 1), r.Row2 + 1, r.Col2 + 1);
            foreach (var c in candidate.Cells())
            {
                if (r.Contains(c) || sheet.Get(c)?.Value is null) continue;
                r = r.Union(RangeRef.Single(c));
                grew = true;
            }
        } while (grew && r.Count < 5_000_000);
        return r;
    }

    // ─────────────────────────────── Formato condicional y validación ───────────────────────────────

    /// <summary>Formato que aplica la primera regla que se cumple (relleno, color de fuente).</summary>
    public static (string? Fill, string? FontColor)? ConditionalStyle(Worksheet sheet, CellRef c)
    {
        foreach (var cf in sheet.ConditionalFormats)
        {
            if (!cf.Range.Contains(c)) continue;
            var v = sheet.ValueAt(c);
            switch (cf.Kind)
            {
                case ConditionKind.GreaterThan when v is double d && d > cf.Value1:
                case ConditionKind.GreaterOrEqual when v is double d5 && d5 >= cf.Value1:
                case ConditionKind.LessOrEqual when v is double d6 && d6 <= cf.Value1:
                case ConditionKind.NotEqualTo when v is double d7 && Math.Abs(d7 - cf.Value1) >= 1e-12:
                case ConditionKind.NotBetween when v is double d8 && (d8 < Math.Min(cf.Value1, cf.Value2) || d8 > Math.Max(cf.Value1, cf.Value2)):
                case ConditionKind.LessThan when v is double d2 && d2 < cf.Value1:
                case ConditionKind.Between when v is double d3 && d3 >= Math.Min(cf.Value1, cf.Value2) && d3 <= Math.Max(cf.Value1, cf.Value2):
                case ConditionKind.EqualTo when v is double d4 && Math.Abs(d4 - cf.Value1) < 1e-12:
                    return (cf.Fill, cf.FontColor);
                case ConditionKind.TextContains when v is string s && s.Contains(cf.Text, StringComparison.CurrentCultureIgnoreCase):
                    return (cf.Fill, cf.FontColor);
                case ConditionKind.Duplicate when v is not null && cf.Range.Cells().Count(o => o != c && V.AreEqual(sheet.ValueAt(o), v) && sheet.ValueAt(o) is not null) > 0:
                    return (cf.Fill, cf.FontColor);
                case ConditionKind.ColorScale when v is double x:
                {
                    var nums = cf.Range.Cells().Select(sheet.ValueAt).OfType<double>().ToList();
                    var min = nums.Min();
                    var max = nums.Max();
                    var t = max == min ? 0.5 : (x - min) / (max - min);
                    return (Blend(cf.LowColor, cf.HighColor, t), null);
                }
            }
        }
        return null;
    }

    private static string Blend(string a, string b, double t)
    {
        static (int R, int G, int B) P(string h) => (Convert.ToInt32(h[1..3], 16), Convert.ToInt32(h[3..5], 16), Convert.ToInt32(h[5..7], 16));
        var (r1, g1, b1) = P(a);
        var (r2, g2, b2) = P(b);
        int L(int x, int y) => (int)Math.Round(x + (y - x) * t);
        return $"#{L(r1, r2):X2}{L(g1, g2):X2}{L(b1, b2):X2}";
    }

    public static DataValidation? ValidationAt(Worksheet sheet, CellRef c) =>
        sheet.Validations.LastOrDefault(v => v.Range.Contains(c));

    /// <summary>Opciones de una lista desplegable (texto separado por comas o rango =A1:A5).</summary>
    public static IReadOnlyList<string> ListOptions(Workbook wb, Worksheet sheet, DataValidation dv)
    {
        var source = dv.ListSource.Trim();
        if (source.StartsWith('='))
        {
            try
            {
                var node = FormulaParser.Parse(source);
                if (node is NameNode n && wb.FindName(n.Name, sheet) is { } name) node = name.Formula;
                if (node is RefNode one) node = new RangeNode(one.Sheet, one.Row, one.Col, one.Row, one.Col, true, true, true, true);
                if (node is RangeNode g)
                {
                    var s = wb.Engine.ResolveSheet(sheet, g.Sheet) ?? sheet;
                    return g.Range.Cells().Select(c => DisplayText(s, c)).Where(t => t.Length > 0).ToList();
                }
            }
            catch (FormulaException)
            {
                return Array.Empty<string>();
            }
        }
        return source.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
    }

    /// <summary>Comprueba si un valor cumple la validación de la celda.</summary>
    public static bool IsValid(Workbook wb, Worksheet sheet, DataValidation dv, object? value)
    {
        if (value is null) return true;
        if (dv.Kind == ValidationKind.List) return ListOptions(wb, sheet, dv).Contains(V.ToText(value), StringComparer.CurrentCultureIgnoreCase);
        double x;
        if (dv.Kind == ValidationKind.TextLength) x = V.ToText(value).Length;
        else if (value is double number) x = number;
        else return false;
        if (dv.Kind == ValidationKind.WholeNumber && x != Math.Floor(x)) return false;

        double? Limit(string? formula, double fixedValue)
        {
            if (formula is null) return fixedValue;
            try { return wb.Engine.EvaluateFormula(sheet, dv.Range.TopLeft, formula) as double?; }
            catch (FormulaException) { return null; }
        }
        // Un límite que no se puede calcular no bloquea la escritura.
        if (Limit(dv.MinFormula, dv.Min) is not { } min || Limit(dv.MaxFormula, dv.Max) is not { } max) return true;
        return dv.Operator switch
        {
            ValidationOperator.NotBetween => x < min || x > max,
            ValidationOperator.Equal => x == min,
            ValidationOperator.NotEqual => x != min,
            ValidationOperator.GreaterThan => x > min,
            ValidationOperator.LessThan => x < min,
            ValidationOperator.GreaterOrEqual => x >= min,
            ValidationOperator.LessOrEqual => x <= min,
            _ => x >= min && x <= max,
        };
    }

    // ─────────────────────────────── Buscar objetivo ───────────────────────────────

    /// <summary>
    /// Busca el valor de <paramref name="changing"/> con el que la fórmula de <paramref name="target"/> da
    /// <paramref name="goal"/>. Si lo encuentra lo deja escrito y lo devuelve; si no, restaura la celda y devuelve null.
    /// </summary>
    public static double? GoalSeek(Workbook wb, Worksheet sheet, CellRef target, double goal, CellRef changing)
    {
        var original = sheet.ValueAt(changing);
        double? Error(double x)
        {
            wb.Engine.SetValue(sheet, changing, x);
            return sheet.ValueAt(target) is double y && double.IsFinite(y) ? y - goal : null;
        }
        var tolerance = Math.Max(1e-9, Math.Abs(goal) * 1e-10);
        bool Done(double? e) => e is { } v && Math.Abs(v) <= tolerance;

        var x0 = original as double? ?? 0;
        var e0 = Error(x0);
        if (Done(e0)) return x0;
        // Secante: resuelve al instante lo lineal y casi todo lo demás.
        var x1 = x0 == 0 ? 1 : x0 * 1.01;
        var e1 = Error(x1);
        for (var i = 0; i < 100 && e0 is not null && e1 is not null; i++)
        {
            if (Done(e1)) return x1;
            if (e1 == e0) break;
            var next = x1 - e1.Value * (x1 - x0) / (e1.Value - e0.Value);
            if (!double.IsFinite(next)) break;
            (x0, e0, x1) = (x1, e1, next);
            e1 = Error(x1);
        }
        // Bisección: se busca un cambio de signo cada vez más lejos.
        var center = original as double? ?? 0;
        double? previous = null;
        var from = 0d;
        foreach (var sign in new[] { 1, -1 })
        {
            previous = Error(center);
            from = center;
            for (var step = 1e-3; step < 1e12; step *= 2)
            {
                var x = center + sign * step;
                var e = Error(x);
                if (Done(e)) return x;
                if (previous is { } p && e is { } q && Math.Sign(p) != Math.Sign(q))
                {
                    double lo = from, hi = x;
                    for (var i = 0; i < 200; i++)
                    {
                        var mid = (lo + hi) / 2;
                        if (Error(mid) is not { } m) break;
                        if (Math.Abs(m) <= tolerance) return mid;
                        if (Math.Sign(m) == Math.Sign(p)) lo = mid;
                        else hi = mid;
                    }
                    break;
                }
                (previous, from) = (e, x);
            }
        }
        wb.Engine.SetValue(sheet, changing, original);
        return null;
    }

    // ─────────────────────────────── Tablas dinámicas ───────────────────────────────

    /// <summary>
    /// Crea o actualiza una tabla dinámica básica: agrupa por un campo de fila (y opcionalmente de columna)
    /// y resume un campo de valores. El resultado son celdas normales en la hoja destino, con totales.
    /// </summary>
    public static Worksheet BuildPivot(Workbook wb, PivotDefinition def)
    {
        var source = wb.FindSheet(def.SourceSheet) ?? throw new InvalidOperationException("La hoja de origen ya no existe.");
        var target = wb.FindSheet(def.TargetSheet);
        if (target is null)
        {
            target = new Worksheet(def.TargetSheet);
            wb.Sheets.Add(target);
        }
        else target.ReplaceCells(new Dictionary<long, Cell>());

        var header = Enumerable.Range(def.Source.Col1, def.Source.Cols).ToDictionary(c => c, c => DisplayText(source, new CellRef(def.Source.Row1, c)));
        var records = Enumerable.Range(def.Source.Row1 + 1, def.Source.Rows - 1)
            .Select(r => (
                Row: DisplayText(source, new CellRef(r, def.RowField)),
                Col: def.ColumnField is int cf ? DisplayText(source, new CellRef(r, cf)) : "",
                Value: source.ValueAt(new CellRef(r, def.ValueField))))
            .Where(x => x.Row.Length > 0)
            .ToList();

        var rowKeys = records.Select(x => x.Row).Distinct().OrderBy(x => x, StringComparer.CurrentCultureIgnoreCase).ToList();
        var colKeys = def.ColumnField is null ? new List<string> { "" } : records.Select(x => x.Col).Distinct().OrderBy(x => x, StringComparer.CurrentCultureIgnoreCase).ToList();
        var aggName = def.Aggregate switch
        {
            Aggregate.Count => "Cuenta de", Aggregate.Average => "Promedio de", Aggregate.Max => "Máx. de", Aggregate.Min => "Mín. de", _ => "Suma de",
        };

        var bold = CellStyle.Default with { Bold = true, Fill = "#DDEBF7" };
        void Put(int r, int c, object? v, CellStyle? style = null)
        {
            var cell = new Cell { Value = v, Style = style ?? CellStyle.Default };
            if (v is double && style is null) cell.Style = CellStyle.Default with { NumberFormat = "#,##0.00" };
            target.Set(new CellRef(r, c), cell);
        }

        Put(0, 0, $"{aggName} {header[def.ValueField]}", CellStyle.Default with { Bold = true, FontSize = 13 });
        Put(2, 0, header[def.RowField], bold);
        for (var j = 0; j < colKeys.Count; j++) Put(2, j + 1, def.ColumnField is null ? aggName + " " + header[def.ValueField] : colKeys[j], bold);
        if (def.ColumnField is not null) Put(2, colKeys.Count + 1, "Total general", bold);

        for (var i = 0; i < rowKeys.Count; i++)
        {
            Put(3 + i, 0, rowKeys[i]);
            for (var j = 0; j < colKeys.Count; j++)
            {
                var vals = records.Where(x => x.Row == rowKeys[i] && x.Col == colKeys[j]).Select(x => x.Value).ToList();
                if (vals.Count > 0) Put(3 + i, j + 1, AggregateValues(vals, def.Aggregate));
            }
            if (def.ColumnField is not null)
                Put(3 + i, colKeys.Count + 1, AggregateValues(records.Where(x => x.Row == rowKeys[i]).Select(x => x.Value).ToList(), def.Aggregate), bold with { Fill = null, NumberFormat = "#,##0.00" });
        }

        var totalRow = 3 + rowKeys.Count;
        Put(totalRow, 0, "Total general", bold);
        for (var j = 0; j < colKeys.Count; j++)
            Put(totalRow, j + 1, AggregateValues(records.Where(x => x.Col == colKeys[j]).Select(x => x.Value).ToList(), def.Aggregate), bold with { NumberFormat = "#,##0.00" });
        if (def.ColumnField is not null)
            Put(totalRow, colKeys.Count + 1, AggregateValues(records.Select(x => x.Value).ToList(), def.Aggregate), bold with { NumberFormat = "#,##0.00" });

        target.ColumnWidths[0] = 160;
        if (!wb.Pivots.Contains(def))
        {
            wb.Pivots.RemoveAll(p => p.TargetSheet == def.TargetSheet);
            wb.Pivots.Add(def);
        }
        wb.Engine.RecalculateAll();
        return target;
    }

    private static double AggregateValues(List<object?> values, Aggregate agg)
    {
        var nums = values.OfType<double>().ToList();
        return agg switch
        {
            Aggregate.Count => values.Count(v => v is not null),
            Aggregate.Average => nums.Count == 0 ? 0 : nums.Average(),
            Aggregate.Max => nums.Count == 0 ? 0 : nums.Max(),
            Aggregate.Min => nums.Count == 0 ? 0 : nums.Min(),
            _ => nums.Sum(),
        };
    }

    // ─────────────────────────────── Buscar y reemplazar ───────────────────────────────

    public static IEnumerable<CellRef> Find(Worksheet sheet, string text, bool matchCase, bool inFormulas)
    {
        var comparison = matchCase ? StringComparison.CurrentCulture : StringComparison.CurrentCultureIgnoreCase;
        return sheet.Cells
            .Where(kv => (inFormulas ? CalcEngine.EditText(kv.Value) : DisplayText(sheet, kv.Key)).Contains(text, comparison))
            .Select(kv => kv.Key)
            .OrderBy(c => c.Row).ThenBy(c => c.Col);
    }

    public static int ReplaceAll(Workbook wb, Worksheet sheet, string find, string replacement, bool matchCase)
    {
        var comparison = matchCase ? StringComparison.CurrentCulture : StringComparison.CurrentCultureIgnoreCase;
        var count = 0;
        foreach (var c in Find(sheet, find, matchCase, inFormulas: true).ToList())
        {
            var text = CalcEngine.EditText(sheet.Get(c));
            var replaced = text.Replace(find, replacement, comparison);
            if (replaced == text) continue;
            if (wb.Engine.SetInput(sheet, c, replaced) is null) count++;
        }
        return count;
    }
}

/// <summary>Importar y exportar CSV (UTF-8 con BOM al exportar; detecta separador y codificación al importar).</summary>
public static class Csv
{
    public static char DetectSeparator(string text)
    {
        var firstLines = string.Join("\n", text.Split('\n').Take(10));
        var candidates = new[] { ',', ';', '\t', '|' };
        return candidates.OrderByDescending(c => firstLines.Count(ch => ch == c)).First();
    }

    public static List<List<string>> Parse(string text, char separator)
    {
        var rows = new List<List<string>>();
        var row = new List<string>();
        var field = new StringBuilder();
        var inQuotes = false;
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (inQuotes)
            {
                if (c == '"')
                {
                    if (i + 1 < text.Length && text[i + 1] == '"') { field.Append('"'); i++; }
                    else inQuotes = false;
                }
                else field.Append(c);
                continue;
            }
            if (c == '"' && field.Length == 0) inQuotes = true;
            else if (c == separator) { row.Add(field.ToString()); field.Clear(); }
            else if (c == '\n' || c == '\r')
            {
                if (c == '\r' && i + 1 < text.Length && text[i + 1] == '\n') i++;
                row.Add(field.ToString());
                field.Clear();
                rows.Add(row);
                row = new List<string>();
            }
            else field.Append(c);
        }
        if (field.Length > 0 || row.Count > 0)
        {
            row.Add(field.ToString());
            rows.Add(row);
        }
        return rows;
    }

    public static Workbook Import(byte[] bytes, string sheetName = "Hoja1")
    {
        var text = Decode(bytes);
        var wb = new Workbook();
        var sheet = new Worksheet(sheetName);
        wb.Sheets.Add(sheet);
        var rows = Parse(text, DetectSeparator(text));
        for (var r = 0; r < rows.Count; r++)
        for (var c = 0; c < rows[r].Count; c++)
        {
            var value = rows[r][c];
            if (value.Length == 0) continue;
            // Las fórmulas de un CSV se importan como texto por seguridad.
            var parsed = value.StartsWith('=') ? value : InputParser.Parse(value, out var fmt);
            var cell = new Cell { Value = parsed };
            if (parsed is double && InputParser.Parse(value, out var suggested) is double && suggested is not null)
                cell.Style = CellStyle.Default with { NumberFormat = suggested };
            sheet.Set(new CellRef(r, c), cell);
        }
        wb.Engine.RecalculateAll();
        return wb;
    }

    public static string Decode(byte[] bytes)
    {
        if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF) return Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3);
        if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE) return Encoding.Unicode.GetString(bytes, 2, bytes.Length - 2);
        try
        {
            return new UTF8Encoding(false, true).GetString(bytes);
        }
        catch (DecoderFallbackException)
        {
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
            return Encoding.GetEncoding(1252).GetString(bytes);
        }
    }

    /// <summary>Exporta los valores mostrados de la hoja.</summary>
    public static byte[] Export(Worksheet sheet, char separator = ',')
    {
        var sb = new StringBuilder();
        if (sheet.UsedRange is { } used)
        {
            for (var r = 0; r <= used.Row2; r++)
            {
                var fields = new List<string>();
                for (var c = 0; c <= used.Col2; c++)
                {
                    var cell = sheet.Get(new CellRef(r, c));
                    var text = cell?.Value switch
                    {
                        null => "",
                        double d when cell.Style.NumberFormat == "General" => d.ToString("R", CultureInfo.InvariantCulture),
                        _ => SheetOps.DisplayText(sheet, new CellRef(r, c)),
                    };
                    if (text.IndexOfAny(new[] { separator, '"', '\n', '\r' }) >= 0) text = "\"" + text.Replace("\"", "\"\"") + "\"";
                    fields.Add(text);
                }
                sb.Append(string.Join(separator, fields)).Append("\r\n");
            }
        }
        return new UTF8Encoding(true).GetPreamble().Concat(Encoding.UTF8.GetBytes(sb.ToString())).ToArray();
    }
}
