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
    // Orden de evaluación de las pendientes (cola: tomar el "primero" de un HashSet es lento tras muchas eliminaciones).
    private readonly Queue<(Worksheet, long)> _dirtyOrder = new();
    // Índice inverso: qué fórmulas leen una celda dada (evita recorrer todas las fórmulas en cada cambio).
    private readonly DependencyIndex _dependents = new();
    private readonly HashSet<(Worksheet, long)> _evaluating = new();
    // Fórmulas matriciales (FILTRAR, UNICOS…) y el bloque que ocupa el resultado de cada una.
    private readonly HashSet<(Worksheet, long)> _arrays = new();
    private readonly Dictionary<(Worksheet, long), RangeRef> _spills = new();
    private readonly List<(Worksheet Sheet, CellRef Cell)> _spillChanged = new();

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
                existing.Array = false;
                existing.SpillOwner = null;
                sheet.Set(cell, existing);
            }
            Unregister(sheet, cell);
            Recalculate(new[] { (sheet, cell) });
            return null;
        }

        if (input.StartsWith('=') && input.Length > 1)
        {
            if (CheckFormula(sheet, input, out var node) is { } error) return error;
            SetFormula(sheet, cell, node!);
            return null;
        }

        var target = sheet.GetOrCreate(cell);
        // Celda con formato Texto: se guarda tal cual (un código como 00123 no pierde los ceros).
        string? suggestedFormat = null;
        var parsed = target.Style.NumberFormat == "@" ? input.StartsWith('\'') ? input[1..] : input : InputParser.Parse(input, out suggestedFormat);
        target.Formula = null;
        target.Array = false;
        target.SpillOwner = null;
        target.Value = parsed;
        if (suggestedFormat is not null && target.Style.NumberFormat == "General")
            target.Style = target.Style with { NumberFormat = suggestedFormat };
        sheet.Set(cell, target);
        Unregister(sheet, cell);
        Recalculate(new[] { (sheet, cell) });
        return null;
    }

    /// <summary>Comprueba una fórmula escrita (sintaxis y nombres). Devuelve el error, o null si es válida.</summary>
    public string? CheckFormula(Worksheet sheet, string input, out Node? node)
    {
        if (!FormulaParser.TryParse(input, out node, out var error)) return error;
        var unknown = FormulaTransform.Descendants(node!).OfType<NameNode>().FirstOrDefault(n => _workbook.FindName(n.Name, sheet) is null);
        return unknown is null ? null : $"Nombre desconocido «{unknown.Name}».";
    }

    public void SetFormula(Worksheet sheet, CellRef cell, Node formula, bool recalc = true)
    {
        var target = sheet.GetOrCreate(cell);
        ClearSpill((sheet, cell.Key));
        target.Formula = formula;
        target.Array = false;
        target.SpillOwner = null;
        Register(sheet, cell, formula);
        if (recalc) Recalculate(new[] { (sheet, cell) });
    }

    /// <summary>Valor directo (sin fórmula), usado al pegar valores o al cargar archivos.</summary>
    public void SetValue(Worksheet sheet, CellRef cell, object? value, bool recalc = true)
    {
        var target = sheet.GetOrCreate(cell);
        target.Formula = null;
        target.Array = false;
        target.SpillOwner = null;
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
            double d when d != 0 && Math.Abs(d) < 1e-9 => d.ToString("R", System.Globalization.CultureInfo.InvariantCulture),
            double d => d.ToString("0.###############", System.Globalization.CultureInfo.InvariantCulture),
            string s when cell.Style.NumberFormat == "@" && !s.StartsWith('=') && !s.StartsWith('\'') => s,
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
        foreach (var node in WithNames(sheet, formula, 0))
        {
            switch (node)
            {
                // SUMAR.SI lee tantas celdas como el rango de criterio aunque el de suma se escriba más corto.
                case FuncNode { Name: "SUMIF" or "AVERAGEIF", Args: { Count: 3 } args } when args[0] is RangeNode test && TopLeft(args[2]) is var (sumSheet, first) && ResolveSheet(sheet, sumSheet) is { } s:
                    list.Add((s, new RangeRef(first.Row, first.Col, Math.Min(CellRef.MaxRows, first.Row + test.Range.Rows) - 1, Math.Min(CellRef.MaxCols, first.Col + test.Range.Cols) - 1)));
                    break;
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
        if (_precedents.TryGetValue(key, out var previous)) _dependents.Remove(key, previous);
        _precedents[key] = list;
        _dependents.Add(key, list);
        if (isVolatile) _volatile.Add(key);
        else _volatile.Remove(key);
        if (sheet.Get(cell)?.Array == true || IsDynamicArray(formula)) _arrays.Add(key);
        else _arrays.Remove(key);
    }

    private static (string? Sheet, CellRef First)? TopLeft(Node node) => node switch
    {
        RefNode r => (r.Sheet, r.Cell),
        RangeNode g => (g.Sheet, g.Range.TopLeft),
        _ => null,
    };

    /// <summary>Nodos de la fórmula y de los nombres definidos que usa.</summary>
    private IEnumerable<Node> WithNames(Worksheet sheet, Node formula, int depth)
    {
        foreach (var node in FormulaTransform.Descendants(formula))
        {
            yield return node;
            if (node is NameNode n && depth < EvalContext.MaxNameDepth && _workbook.FindName(n.Name, sheet) is { } name)
                foreach (var inner in WithNames(sheet, name.Formula, depth + 1)) yield return inner;
        }
    }

    /// <summary>La fórmula devuelve un bloque de celdas que se desborda hacia abajo y a la derecha.</summary>
    public static bool IsDynamicArray(Node? formula) => formula is FuncNode { Name: "FILTER" or "UNIQUE" or "SORT" or "SEQUENCE" };

    /// <summary>Bloque que ocupa el resultado de una fórmula matricial (null si no se desborda).</summary>
    public RangeRef? SpillRange(Worksheet sheet, CellRef cell) =>
        _spills.TryGetValue((sheet, cell.Key), out var range) ? range : null;

    private void Unregister(Worksheet sheet, CellRef cell)
    {
        if (_precedents.Remove((sheet, cell.Key), out var previous)) _dependents.Remove((sheet, cell.Key), previous);
        _volatile.Remove((sheet, cell.Key));
        _arrays.Remove((sheet, cell.Key));
        ClearSpill((sheet, cell.Key));
    }

    private void ClearSpill((Worksheet Sheet, long Cell) owner, RangeRef? except = null)
    {
        if (!_spills.Remove(owner, out var range)) return;
        foreach (var at in range.Cells())
        {
            if (except?.Contains(at) == true || owner.Sheet.Get(at) is not { } cell || cell.SpillOwner != owner.Cell) continue;
            cell.SpillOwner = null;
            cell.Value = null;
            owner.Sheet.Set(at, cell);
            _spillChanged.Add((owner.Sheet, at));
        }
    }

    /// <summary>Reparte el resultado de una fórmula matricial. Si no hay sitio, #¡DESBORDAMIENTO!</summary>
    private object? Spill(Worksheet sheet, CellRef at, RangeValue values)
    {
        var owner = (Sheet: sheet, Cell: at.Key);
        if (values.Rows == 0 || values.Cols == 0) { ClearSpill(owner); return CalcError.Calc; }
        var range = new RangeRef(at.Row, at.Col, at.Row + values.Rows - 1, at.Col + values.Cols - 1);
        var blocked = !new CellRef(range.Row2, range.Col2).IsValid || range.Cells().Any(c => c != at && sheet.Get(c) is { } x &&
            (x.Formula is not null || (x.Value is not null && x.SpillOwner != at.Key)));
        ClearSpill(owner, blocked ? null : range);
        if (blocked) return CalcError.Spill;
        foreach (var c in range.Cells())
        {
            if (c == at) continue;
            var value = values[c.Row - at.Row, c.Col - at.Col] ?? 0d;
            var cell = sheet.GetOrCreate(c);
            if (cell.SpillOwner != at.Key || !Equals(cell.Value, value)) _spillChanged.Add((sheet, c));
            cell.Value = value;
            cell.SpillOwner = at.Key;
            sheet.Set(c, cell);
        }
        _spills[owner] = range;
        return values[0, 0] ?? 0d;
    }

    /// <summary>Reconstruye el índice de dependencias (tras cargar un archivo o cambios estructurales).</summary>
    public void RebuildDependencies()
    {
        _precedents.Clear();
        _dependents.Clear();
        _volatile.Clear();
        _arrays.Clear();
        foreach (var sheet in _workbook.Sheets)
        foreach (var (cell, c) in sheet.Cells)
            if (c.Formula is not null) Register(sheet, cell, c.Formula);
    }

    public Worksheet? ResolveSheet(Worksheet current, string? name) =>
        name is null ? current : _workbook.FindSheet(name);

    // ─────────────────────────────── Recálculo ───────────────────────────────

    public void RecalculateAll()
    {
        // Los resultados desbordados se borran y se vuelven a repartir (la hoja puede haber cambiado de forma).
        _spills.Clear();
        foreach (var sheet in _workbook.Sheets)
        foreach (var (at, cell) in sheet.Cells.Where(kv => kv.Value.SpillOwner is not null).ToList())
        {
            cell.SpillOwner = null;
            if (cell.Formula is null) cell.Value = null;
            sheet.Set(at, cell);
        }
        RebuildDependencies();
        _dirty.Clear();
        _dirtyOrder.Clear();
        _spillChanged.Clear();
        foreach (var key in _precedents.Keys) MarkDirty(key);
        Settle();
    }

    /// <summary>Evalúa lo pendiente y, si una fórmula matricial cambió celdas vecinas, también lo que depende de ellas.</summary>
    private void Settle()
    {
        EvaluateDirty();
        for (var round = 0; round < 20 && _spillChanged.Count > 0; round++)
        {
            var changed = _spillChanged.ToList();
            _spillChanged.Clear();
            Propagate(changed);
            EvaluateDirty();
        }
        _spillChanged.Clear();
    }

    /// <summary>Recalcula las fórmulas que dependen (directa o indirectamente) de las celdas cambiadas.</summary>
    public void Recalculate(IEnumerable<(Worksheet Sheet, CellRef Cell)> changed)
    {
        // Las volátiles (y las matriciales, por si ahora tienen sitio) cambian siempre, y con ellas lo que las lee.
        Propagate(changed.Concat(_volatile.Concat(_arrays).Select(k => (k.Item1, CellRef.FromKey(k.Item2)))).ToList());
        Settle();
    }

    private void Propagate(IEnumerable<(Worksheet Sheet, CellRef Cell)> changed)
    {
        var frontier = new Queue<(Worksheet Sheet, CellRef Cell)>(changed);
        var seen = new HashSet<(Worksheet, long)>();
        foreach (var c in frontier)
        {
            seen.Add((c.Sheet, c.Cell.Key));
            if (_precedents.ContainsKey((c.Sheet, c.Cell.Key))) MarkDirty((c.Sheet, c.Cell.Key));
        }

        while (frontier.Count > 0)
        {
            var (sheet, cell) = frontier.Dequeue();
            foreach (var dependent in _dependents.Find(sheet, cell))
            {
                if (!seen.Add(dependent)) continue;
                MarkDirty(dependent);
                frontier.Enqueue((dependent.Sheet, CellRef.FromKey(dependent.Cell)));
            }
        }
    }

    private void MarkDirty((Worksheet, long) key)
    {
        if (_dirty.Add(key)) _dirtyOrder.Enqueue(key);
    }

    private void EvaluateDirty()
    {
        while (_dirtyOrder.TryDequeue(out var key))
            if (_dirty.Contains(key)) EvaluateCell(key.Item1, CellRef.FromKey(key.Item2));
        _dirty.Clear();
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
            if (result is RangeValue values && _arrays.Contains(key)) target.Value = Spill(sheet, cell, values);
            else
            {
                ClearSpill(key);
                target.Value = Evaluator.Finalize(result, ctx);
            }
        }
        catch (CalcErrorException ex)
        {
            target.Value = ex.Error;
        }
        catch (Exception ex) when (ex is ArithmeticException or ArgumentException or InvalidOperationException or FormatException or IndexOutOfRangeException or InvalidCastException)
        {
            // Datos que una función no esperaba: error en esa celda, sin dejar el resto del libro a medio calcular.
            target.Value = CalcError.Value;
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

/// <summary>Continúa un cálculo muy profundo en un hilo con pila grande, esperando su resultado.</summary>
internal static class DeepStack
{
    private const int StackBytes = 256 * 1024 * 1024; // sólo se reserva; la memoria se usa según haga falta

    public static T Run<T>(Func<T> action)
    {
        T result = default!;
        System.Runtime.ExceptionServices.ExceptionDispatchInfo? error = null;
        var thread = new Thread(() =>
        {
            try { result = action(); }
            catch (Exception ex) { error = System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(ex); }
        }, StackBytes) { IsBackground = true, CurrentCulture = Thread.CurrentThread.CurrentCulture };
        thread.Start();
        thread.Join();
        error?.Throw();
        return result;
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

    internal const int MaxNameDepth = 16;
    private int _nameDepth;

    /// <summary>Valor de un nombre definido (#¿NOMBRE? si no existe).</summary>
    public object? EvaluateName(string name)
    {
        if (Engine.Workbook.FindName(name, Sheet) is not { } defined) return CalcError.Name;
        if (_nameDepth >= MaxNameDepth) return CalcError.Circular;
        _nameDepth++;
        try { return Evaluate(defined.Formula); }
        finally { _nameDepth--; }
    }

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
            if (range.Count > 2_000_000)
                range = new RangeRef(range.Row1, range.Col1, range.Row2, Math.Max(range.Col1, used is null ? 0 : Math.Min(range.Col2, used.Value.Col2)));
            if (range.Count > 20_000_000) throw new CalcErrorException(CalcError.Num);
        }
        var values = new object?[range.Rows, range.Cols];
        for (var r = 0; r < range.Rows; r++)
        for (var c = 0; c < range.Cols; c++)
            values[r, c] = Engine.ValueOf(sheet, new CellRef(range.Row1 + r, range.Col1 + c));
        return new RangeValue(values, range, sheet);
    }
}

/// <summary>
/// Índice inverso de dependencias: para una celda, las fórmulas cuyos rangos la incluyen. Los rangos
/// pequeños se reparten en cubetas por columna y bloque de 256 filas; los muy grandes (columnas enteras)
/// van a una lista aparte, que suele ser corta. Así un cambio cuesta lo que sus dependientes, no lo que el libro.
/// </summary>
internal sealed class DependencyIndex
{
    private const int BlockBits = 8;
    private const int MaxBuckets = 256;
    private readonly Dictionary<(Worksheet Sheet, int Col, int Block), List<(RangeRef Range, (Worksheet Sheet, long Cell) Dependent)>> _buckets = new();
    private readonly List<(Worksheet Sheet, RangeRef Range, (Worksheet Sheet, long Cell) Dependent)> _large = new();

    public void Clear()
    {
        _buckets.Clear();
        _large.Clear();
    }

    private static bool IsLarge(RangeRef r) =>
        (long)r.Cols * ((r.Row2 >> BlockBits) - (r.Row1 >> BlockBits) + 1) > MaxBuckets;

    public void Add((Worksheet Sheet, long Cell) dependent, IEnumerable<(Worksheet Sheet, RangeRef Range)> precedents)
    {
        foreach (var (sheet, range) in precedents)
        {
            if (IsLarge(range))
            {
                _large.Add((sheet, range, dependent));
                continue;
            }
            for (var col = range.Col1; col <= range.Col2; col++)
            for (var block = range.Row1 >> BlockBits; block <= range.Row2 >> BlockBits; block++)
            {
                if (!_buckets.TryGetValue((sheet, col, block), out var list)) _buckets[(sheet, col, block)] = list = new();
                list.Add((range, dependent));
            }
        }
    }

    public void Remove((Worksheet Sheet, long Cell) dependent, IEnumerable<(Worksheet Sheet, RangeRef Range)> precedents)
    {
        foreach (var (sheet, range) in precedents)
        {
            if (IsLarge(range))
            {
                var i = _large.FindIndex(e => e.Dependent == dependent && e.Sheet == sheet && e.Range == range);
                if (i >= 0) _large.RemoveAt(i);
                continue;
            }
            for (var col = range.Col1; col <= range.Col2; col++)
            for (var block = range.Row1 >> BlockBits; block <= range.Row2 >> BlockBits; block++)
            {
                if (!_buckets.TryGetValue((sheet, col, block), out var list)) continue;
                var i = list.FindIndex(e => e.Dependent == dependent && e.Range == range);
                if (i >= 0) list.RemoveAt(i);
                if (list.Count == 0) _buckets.Remove((sheet, col, block));
            }
        }
    }

    /// <summary>Fórmulas que leen la celda (puede repetir alguna; el que llama lo filtra).</summary>
    public IEnumerable<(Worksheet Sheet, long Cell)> Find(Worksheet sheet, CellRef cell)
    {
        if (_buckets.TryGetValue((sheet, cell.Col, cell.Row >> BlockBits), out var list))
            foreach (var (range, dependent) in list)
                if (range.Contains(cell)) yield return dependent;
        foreach (var (s, range, dependent) in _large)
            if (s == sheet && range.Contains(cell)) yield return dependent;
    }
}
