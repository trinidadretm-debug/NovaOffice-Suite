using static NovaOffice.Calc.Engine.Functions.FunctionRegistry;

namespace NovaOffice.Calc.Engine.Functions;

/// <summary>Funciones que devuelven un bloque de celdas: FILTRAR, UNICOS, ORDENAR y SECUENCIA.</summary>
internal static class DynamicArrays
{
    private const string C = "Búsqueda y referencia";

    public static IEnumerable<FunctionDef> Defs()
    {
        yield return F("FILTER", "FILTRAR", 2, 3, C, "FILTRAR(matriz, incluir, [si_vacío])", "Devuelve las filas (o columnas) que cumplen una condición.", a =>
        {
            var data = a.Range(0);
            var include = a.Range(1);
            var byRow = include.Cols == 1 && include.Rows == data.Rows;
            if (!byRow && !(include.Rows == 1 && include.Cols == data.Cols)) return CalcError.Value;
            var keep = new List<int>();
            for (var i = 0; i < (byRow ? data.Rows : data.Cols); i++)
            {
                var flag = V.ToBool(byRow ? include[i, 0] : include[0, i]);
                if (flag is CalcError e) return e;
                if ((bool)flag) keep.Add(i);
            }
            if (keep.Count == 0) return a.IsMissing(2) ? CalcError.Calc : a.Raw(2);
            return Pick(data, keep, byRow);
        });
        yield return F("UNIQUE", "UNICOS", 1, 3, C, "UNICOS(matriz, [por_columna], [exactamente_una_vez])", "Valores (o filas) sin repetir.", a =>
        {
            var data = a.Range(0);
            var byRow = !a.Bool(1, false);
            var once = a.Bool(2, false);
            var counts = new Dictionary<string, (int First, int Count)>(StringComparer.CurrentCultureIgnoreCase);
            for (var i = 0; i < (byRow ? data.Rows : data.Cols); i++)
            {
                var key = string.Join('\u0001', Line(data, i, byRow).Select(v => v?.GetType().Name + "\u0002" + V.ToText(v)));
                counts[key] = counts.TryGetValue(key, out var c) ? (c.First, c.Count + 1) : (i, 1);
            }
            var keep = counts.Values.Where(c => !once || c.Count == 1).Select(c => c.First).Order().ToList();
            return keep.Count == 0 ? CalcError.Calc : Pick(data, keep, byRow);
        });
        yield return F("SORT", "ORDENAR", 1, 4, C, "ORDENAR(matriz, [índice], [orden], [por_columna])", "Ordena un bloque (orden: 1 ascendente, -1 descendente).", a =>
        {
            var data = a.Range(0);
            var index = a.Int(1, 1) - 1;
            var order = a.Int(2, 1);
            var byRow = !a.Bool(3, false);
            if (index < 0 || index >= (byRow ? data.Cols : data.Rows) || order is not (1 or -1)) return CalcError.Value;
            object? Key(int i) => byRow ? data[i, index] : data[index, i];
            var lines = Enumerable.Range(0, byRow ? data.Rows : data.Cols);
            // Como en Excel, las celdas vacías van siempre al final.
            var sorted = lines.OrderBy(i => Key(i) is null).ThenBy(i => i, Comparer<int>.Create((x, y) => order * V.Compare(Key(x), Key(y))));
            return Pick(data, sorted.ToList(), byRow);
        });
        yield return F("SEQUENCE", "SECUENCIA", 1, 4, C, "SECUENCIA(filas, [columnas], [inicio], [paso])", "Serie de números consecutivos.", a =>
        {
            var rows = a.Int(0);
            var cols = a.Int(1, 1);
            if (rows < 1 || cols < 1) return CalcError.Calc;
            if ((long)rows * cols > 1_000_000) return CalcError.Num;
            var start = a.Number(2, 1);
            var step = a.Number(3, 1);
            var values = new object?[rows, cols];
            for (var i = 0; i < rows * cols; i++) values[i / cols, i % cols] = start + step * i;
            return new RangeValue(values);
        });
    }

    private static IEnumerable<object?> Line(RangeValue data, int i, bool byRow) =>
        Enumerable.Range(0, byRow ? data.Cols : data.Rows).Select(j => byRow ? data[i, j] : data[j, i]);

    private static RangeValue Pick(RangeValue data, List<int> lines, bool byRow)
    {
        var values = new object?[byRow ? lines.Count : data.Rows, byRow ? data.Cols : lines.Count];
        for (var r = 0; r < values.GetLength(0); r++)
        for (var c = 0; c < values.GetLength(1); c++)
            values[r, c] = byRow ? data[lines[r], c] : data[r, lines[c]];
        return new RangeValue(values);
    }
}
