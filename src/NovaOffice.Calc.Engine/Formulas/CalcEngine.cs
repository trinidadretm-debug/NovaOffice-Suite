using NovaOffice.Calc.Engine.Functions;

namespace NovaOffice.Calc.Engine.Formulas;

/// <summary>Error de cálculo que se propaga como valor (#¡VALOR!, #N/D…).</summary>
public sealed class CalcErrorException(CalcError error) : Exception(error.Display)
{
    public CalcError Error { get; } = error;
}

/// <summary>
/// Motor de cálculo del libro: guarda entradas, mantiene las dependencias entre celdas y
/// recalcula sólo lo afectado por cada cambio (más las funciones volátiles como HOY o ALEATORIO).
/// </summary>
public sealed class CalcEngine
{
    private readonly Workbook _workbook;
    private readonly Dictionary<(Worksheet Sheet, long Cell), List<(Worksheet Sheet, RangeRef Range)>> _precedents = new();
    private readonly HashSet<(Worksheet, long)> _volatile = new();
    private readonly HashSet<(Worksheet, long)> _dirty = new();
    private readonly HashSet<(Worksheet, long)> _evaluating = new();

    public CalcEngine(Workbook workbook) => _workbook = workbook;

    /// <summary>Fecha "de hoy" usada por HOY/AHORA (se puede fijar en pruebas).</summary>
    public Func<DateTime> Now { get; set; } = () => DateTime.Now;

    public Random Random { get; set; } = new();

    public Workbook Workbook => _workbook;

    // ─────────────────────────────── Edición ───────────────────────────────

    /// <summary>
    /// Escribe lo que tecleó el usuario en una celda (texto, número, fecha, porcentaje o fórmula).
    /// Devuelve un mensaje de error si la fórmula no es válida (la celda no cambia).
    /// </summary>
    public string? SetInput(Worksheet sheet, CellRef cell, string? input)
    {
        if (string.IsNullOrEmpty(input))
        {
            var existing = sheet.Get(cell);
            if (existing is not null)
            {
                existing.Value = null;
                existing.Formula = null;
                sheet.Set(cell, existing);
            }
            Unregister(sheet, cell);
            Recalculate(new[] { (sheet, cell) });
            return null;
        }

        if (input.StartsWith('=') && input.Length > 1)
        {
            if (!FormulaParser.TryParse(input, out var node, out var error)) return error;
            SetFormula(sheet, cell, node!);
            return null;
        }

        var parsed = InputParser.Parse(input, out var suggestedFormat);
        var target = sheet.GetOrCreate(cell);
        target.Formula = null;
        target.Value = parsed;
        if (suggestedFormat is not null && target.Style.NumberFormat == "General")
            target.Style = target.Style with { NumberFormat = suggestedFormat };
        sheet.Set(cell, target);
        Unregister(sheet, cell);
        Recalculate(new[] { (sheet, cell) });
        return null;
    }

    public void SetFormula(Worksheet sheet, CellRef cell, Node formula, bool recalc = true)
    {
        var target = sheet.GetOrCreate(cell);
        target.Formula = formula;
        Register(sheet, cell, formula);
        if (recalc) Recalculate(new[] { (sheet, cell) });
    }

    /// <summary>Valor directo (sin fórmula), usado al pegar valores o al cargar archivos.</summary>
    public void SetValue(Worksheet sheet, CellRef cell, object? value, bool recalc = true)
    {
        var target = sheet.GetOrCreate(cell);
        target.Formula = null;
        target.Value = value;
        sheet.Set(cell, target);
        Unregister(sheet, cell);
        if (recalc) Recalculate(new[] { (sheet, cell) });
    }

    /// <summary>Texto para editar: la fórmula en español con "=", o el valor.</summary>
    public static string EditText(Cell? cell)
    {
        if (cell is null) return "";
        if (cell.Formula is not null) return "=" + FormulaPrinter.Print(cell.Formula, spanish: true);
        return cell.Value switch
        {
            null => "",
            double d when NumberFormatter.IsDateFormat(cell.Style.NumberFormat) => NumberFormatter.Format(d, cell.Style.NumberFormat).Text,
            double d when cell.Style.NumberFormat.Contains('%') => V.FormatGeneral(d * 100) + "%",
            double d => d.ToString("0.###############", System.Globalization.CultureInfo.InvariantCulture),
            string s when InputParser.LooksNonText(s) => "'" + s,
            _ => V.ToText(cell.Value),
        };
    }

    // ─────────────────────────────── Dependencias ───────────────────────────────

    private void Register(Worksheet sheet, CellRef cell, Node formula)
    {
        var key = (sheet, cell.Key);
        var list = new List<(Worksheet, RangeRef)>();
        var isVolatile = false;
        foreach (var node in FormulaTransform.Descendants(formula))
        {
            switch (node)
            {
                case RefNode r when ResolveSheet(sheet, r.Sheet) is { } s:
                    list.Add((s, RangeRef.Single(r.Cell)));
                    break;
                case RangeNode g when ResolveSheet(sheet, g.Sheet) is { } s:
                    list.Add((s, g.Range));
                    break;
                case FuncNode f when FunctionRegistry.Find(f.Name)?.Volatile == true:
                    isVolatile = true;
                    break;
            }
        }
        _precedents[key] = list;
        if (isVolatile) _volatile.Add(key);
        else _volatile.Remove(key);
    }

    private void Unregister(Worksheet sheet, CellRef cell)
    {
        _precedents.Remove((sheet, cell.Key));
        _volatile.Remove((sheet, cell.Key));
    }

    /// <summary>Reconstruye el índice de dependencias (tras cargar un archivo o cambios estructurales).</summary>
    public void RebuildDependencies()
    {
        _precedents.Clear();
        _volatile.Clear();
        foreach (var sheet in _workbook.Sheets)
        foreach (var (cell, c) in sheet.Cells)
            if (c.Formula is not null) Register(sheet, cell, c.Formula);
    }

    public Worksheet? ResolveSheet(Worksheet current, string? name) =>
        name is null ? current : _workbook.FindSheet(name);

    // ─────────────────────────────── Recálculo ───────────────────────────────

    public void RecalculateAll()
    {
        RebuildDependencies();
        _dirty.Clear();
        foreach (var key in _precedents.Keys) _dirty.Add(key);
        EvaluateDirty();
    }

    /// <summary>Recalcula las fórmulas que dependen (directa o indirectamente) de las celdas cambiadas.</summary>
    public void Recalculate(IEnumerable<(Worksheet Sheet, CellRef Cell)> changed)
    {
        var frontier = new Queue<(Worksheet Sheet, CellRef Cell)>(changed);
        var seen = new HashSet<(Worksheet, long)>();
        foreach (var c in frontier)
        {
            seen.Add((c.Sheet, c.Cell.Key));
            if (_precedents.ContainsKey((c.Sheet, c.Cell.Key))) _dirty.Add((c.Sheet, c.Cell.Key));
        }

        while (frontier.Count > 0)
        {
            var (sheet, cell) = frontier.Dequeue();
            foreach (var (dependent, precedents) in _precedents)
            {
                if (seen.Contains(dependent)) continue;
                if (!precedents.Any(p => p.Sheet == sheet && p.Range.Contains(cell))) continue;
                seen.Add(dependent);
                _dirty.Add(dependent);
                frontier.Enqueue((dependent.Sheet, CellRef.FromKey(dependent.Cell)));
            }
        }

        foreach (var v in _volatile) _dirty.Add(v);
        EvaluateDirty();
    }

    private void EvaluateDirty()
    {
        while (_dirty.Count > 0)
        {
            var key = _dirty.First();
            EvaluateCell(key.Item1, CellRef.FromKey(key.Item2));
        }
    }

    private void EvaluateCell(Worksheet sheet, CellRef cell)
    {
        var key = (sheet, cell.Key);
        if (!_dirty.Contains(key)) return;
        var target = sheet.Get(cell);
        if (target?.Formula is null)
        {
            _dirty.Remove(key);
            return;
        }

        if (!_evaluating.Add(key))
        {
            // Referencia circular: la celda depende de sí misma.
            target.Value = CalcError.Circular;
            _dirty.Remove(key);
            return;
        }

        try
        {
            var ctx = new EvalContext(this, sheet, cell);
            var result = ctx.Evaluate(target.Formula);
            target.Value = Evaluator.Finalize(result, ctx);
        }
        catch (CalcErrorException ex)
        {
            target.Value = ex.Error;
        }
        catch (StackOverflowException)
        {
            target.Value = CalcError.Circular;
        }
        finally
        {
            _evaluating.Remove(key);
            _dirty.Remove(key);
        }
    }

    /// <summary>Valor actual de una celda, calculándola antes si está pendiente.</summary>
    public object? ValueOf(Worksheet sheet, CellRef cell)
    {
        var key = (sheet, cell.Key);
        if (_evaluating.Contains(key)) throw new CalcErrorException(CalcError.Circular);
        if (_dirty.Contains(key)) EvaluateCell(sheet, cell);
        return sheet.Get(cell)?.Value;
    }

    /// <summary>Evalúa una fórmula suelta en el contexto de una celda (sin guardarla).</summary>
    public object? EvaluateFormula(Worksheet sheet, CellRef at, string formula)
    {
        var node = FormulaParser.Parse(formula);
        try
        {
            var ctx = new EvalContext(this, sheet, at);
            return Evaluator.Finalize(ctx.Evaluate(node), ctx);
        }
        catch (CalcErrorException ex)
        {
            return ex.Error;
        }
    }
}

/// <summary>Contexto de evaluación: hoja y celda donde está la fórmula.</summary>
public sealed class EvalContext
{
    public EvalContext(CalcEngine engine, Worksheet sheet, CellRef cell)
    {
        Engine = engine;
        Sheet = sheet;
        Cell = cell;
    }

    public CalcEngine Engine { get; }
    public Worksheet Sheet { get; }
    public CellRef Cell { get; }

    public object? Evaluate(Node node) => Evaluator.Evaluate(node, this);

    public Worksheet SheetFor(string? name) =>
        Engine.ResolveSheet(Sheet, name) ?? throw new CalcErrorException(CalcError.Ref);

    public RangeValue ReadRange(Worksheet sheet, RangeRef range, bool wholeColumns = false)
    {
        if (wholeColumns || range.Count > 2_000_000)
        {
            // Columnas completas: sólo hasta la última fila usada.
            var used = sheet.UsedRange;
            var lastRow = used is null ? 0 : Math.Min(range.Row2, used.Value.Row2);
            range = new RangeRef(range.Row1, range.Col1, Math.Max(range.Row1, lastRow), range.Col2);
        }
        var values = new object?[range.Rows, range.Cols];
        for (var r = 0; r < range.Rows; r++)
        for (var c = 0; c < range.Cols; c++)
            values[r, c] = Engine.ValueOf(sheet, new CellRef(range.Row1 + r, range.Col1 + c));
        return new RangeValue(values, range, sheet);
    }
}
