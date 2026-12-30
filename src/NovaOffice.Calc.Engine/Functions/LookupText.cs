using System.Globalization;
using System.Text;
using NovaOffice.Calc.Engine.Formulas;
using static NovaOffice.Calc.Engine.Functions.FunctionRegistry;

namespace NovaOffice.Calc.Engine.Functions;

internal static class LookupFunctions
{
    public static IEnumerable<FunctionDef> Defs()
    {
        const string C = "Búsqueda y referencia";
        yield return F("VLOOKUP", "BUSCARV", 3, 4, C, "BUSCARV(valor_buscado, matriz, indicador_columnas, [ordenado])", "Busca en la primera columna y devuelve el valor de otra columna.", a =>
        {
            var table = a.Range(1);
            var col = a.Int(2);
            if (col < 1) return CalcError.Value;
            if (col > table.Cols) return CalcError.Ref;
            var row = Find(Column(table, 0), a.Scalar(0), approximate: a.Bool(3, true));
            return row < 0 ? CalcError.NA : table[row, col - 1];
        });
        yield return F("HLOOKUP", "BUSCARH", 3, 4, C, "BUSCARH(valor_buscado, matriz, indicador_filas, [ordenado])", "Busca en la primera fila y devuelve el valor de otra fila.", a =>
        {
            var table = a.Range(1);
            var row = a.Int(2);
            if (row < 1) return CalcError.Value;
            if (row > table.Rows) return CalcError.Ref;
            var col = Find(Row(table, 0), a.Scalar(0), approximate: a.Bool(3, true));
            return col < 0 ? CalcError.NA : table[row - 1, col];
        });
        yield return F("XLOOKUP", "BUSCARX", 3, 6, C, "BUSCARX(valor_buscado, matriz_buscada, matriz_devuelta, [si_no_se_encuentra], [modo_coincidencia], [modo_búsqueda])", "Búsqueda moderna en cualquier dirección.", a =>
        {
            var lookIn = a.Range(1);
            var returns = a.Range(2);
            var vertical = lookIn.Cols == 1;
            var list = vertical ? Column(lookIn, 0) : Row(lookIn, 0);
            var mode = a.Int(4, 0);
            var reverse = a.Int(5, 1) < 0;
            var index = XFind(list, a.Scalar(0), mode, reverse);
            if (index < 0) return a.IsMissing(3) ? CalcError.NA : a.Raw(3);
            if (vertical)
            {
                if (index >= returns.Rows) return CalcError.Value;
                return returns.Cols == 1 ? returns[index, 0] : new RangeValue(Slice(returns, index, true));
            }
            if (index >= returns.Cols) return CalcError.Value;
            return returns.Rows == 1 ? returns[0, index] : new RangeValue(Slice(returns, index, false));
        });
        foreach (var def in DynamicArrays.Defs()) yield return def;
        yield return F("LOOKUP", "BUSCAR", 2, 3, C, "BUSCAR(valor_buscado, vector_de_búsqueda, [vector_de_resultado])", "Búsqueda aproximada en una fila o columna.", a =>
        {
            var look = a.Range(1);
            var list = look.Cols == 1 || look.Rows > look.Cols ? Column(look, 0) : Row(look, 0);
            var i = Find(list, a.Scalar(0), approximate: true);
            if (i < 0) return CalcError.NA;
            if (a.IsMissing(2))
            {
                var lastCol = look.Rows > look.Cols ? Column(look, look.Cols - 1) : Row(look, look.Rows - 1);
                return lastCol[i];
            }
            var result = a.Range(2).Flatten().ToList();
            return i < result.Count ? result[i] : CalcError.NA;
        });
        yield return F("MATCH", "COINCIDIR", 2, 3, C, "COINCIDIR(valor_buscado, matriz, [tipo_de_coincidencia])", "Posición de un valor en una lista.", a =>
        {
            var range = a.Range(1);
            var list = range.Cols == 1 ? Column(range, 0) : Row(range, 0);
            var type = a.Int(2, 1);
            var value = a.Scalar(0);
            var i = type switch
            {
                0 => Find(list, value, approximate: false),
                1 => Find(list, value, approximate: true),
                _ => FindDescending(list, value),
            };
            return i < 0 ? CalcError.NA : (double)(i + 1);
        });
        yield return F("XMATCH", "COINCIDIRX", 2, 4, C, "COINCIDIRX(valor_buscado, matriz, [modo_coincidencia], [modo_búsqueda])", "Posición de un valor (moderna).", a =>
        {
            var range = a.Range(1);
            var list = range.Cols == 1 ? Column(range, 0) : Row(range, 0);
            var i = XFind(list, a.Scalar(0), a.Int(2, 0), a.Int(3, 1) < 0);
            return i < 0 ? CalcError.NA : (double)(i + 1);
        });
        yield return F("INDEX", "INDICE", 2, 3, C, "INDICE(matriz, núm_fila, [núm_columna])", "Valor en la fila y columna indicadas.", a =>
        {
            var range = a.Range(0);
            var row = a.Int(1);
            var col = a.Int(2, range.Rows == 1 && a.Count == 2 ? row : 1);
            if (range.Rows == 1 && a.Count == 2) row = 1;
            if (row < 0 || col < 0 || row > range.Rows || col > range.Cols) return CalcError.Ref;
            if (row == 0 && col > 0) return new RangeValue(Slice(range, col - 1, false));
            if (col == 0 && row > 0) return new RangeValue(Slice(range, row - 1, true));
            return range[Math.Max(0, row - 1), Math.Max(0, col - 1)];
        });
        yield return F("CHOOSE", "ELEGIR", 2, 255, C, "ELEGIR(núm_índice, valor1, [valor2], …)", "Elige un valor de la lista según su posición.", a =>
        {
            var i = a.Int(0);
            return i < 1 || i >= a.Count ? CalcError.Value : a.Raw(i);
        });
        yield return F("ROW", "FILA", 0, 1, C, "FILA([referencia])", "Número de fila.", a => (double)(RefOf(a, 0)?.Row1 ?? a.Context.Cell.Row) + 1);
        yield return F("COLUMN", "COLUMNA", 0, 1, C, "COLUMNA([referencia])", "Número de columna.", a => (double)(RefOf(a, 0)?.Col1 ?? a.Context.Cell.Col) + 1);
        yield return F("ROWS", "FILAS", 1, 1, C, "FILAS(matriz)", "Número de filas.", a => (double)(RefOf(a, 0)?.Rows ?? a.Range(0).Rows));
        yield return F("COLUMNS", "COLUMNAS", 1, 1, C, "COLUMNAS(matriz)", "Número de columnas.", a => (double)(RefOf(a, 0)?.Cols ?? a.Range(0).Cols));
        yield return F("OFFSET", "DESREF", 3, 5, C, "DESREF(ref, filas, columnas, [alto], [ancho])", "Rango desplazado desde una referencia.", a =>
        {
            var baseRef = RefOf(a, 0) ?? throw Helpers.Err(CalcError.Value);
            var sheet = a.Context.SheetFor(SheetOf(a.Node(0)));
            var r1 = baseRef.Row1 + a.Int(1);
            var c1 = baseRef.Col1 + a.Int(2);
            var h = a.Int(3, baseRef.Rows);
            var w = a.Int(4, baseRef.Cols);
            if (h < 1 || w < 1 || !new CellRef(r1, c1).IsValid || !new CellRef(r1 + h - 1, c1 + w - 1).IsValid) return CalcError.Ref;
            var range = new RangeRef(r1, c1, r1 + h - 1, c1 + w - 1);
            return range.IsSingleCell ? a.Context.Engine.ValueOf(sheet, range.TopLeft) : a.Context.ReadRange(sheet, range);
        }, isVolatile: true);
        yield return F("INDIRECT", "INDIRECTO", 1, 2, C, "INDIRECTO(ref_texto)", "Referencia indicada por un texto.", a =>
        {
            var text = a.Text(0);
            if (!FormulaParser.TryParse(text, out var node, out _) || node is not (RefNode or RangeNode)) return CalcError.Ref;
            return a.Context.Evaluate(node!);
        }, isVolatile: true);
        yield return F("ADDRESS", "DIRECCION", 2, 5, C, "DIRECCION(fila, columna, [abs], [a1], [hoja])", "Texto de una referencia de celda.", a =>
        {
            var row = a.Int(0);
            var col = a.Int(1);
            if (row < 1 || col < 1) return CalcError.Value;
            var abs = a.Int(2, 1);
            var text = (abs is 1 or 3 ? "$" : "") + CellRef.ColumnName(col - 1) + (abs is 1 or 2 ? "$" : "") + row;
            return a.IsMissing(4) ? text : FormulaPrinter.SheetPrefix(a.Text(4)) + text;
        });
    }

    private static string? SheetOf(Node n) => n switch { RefNode r => r.Sheet, RangeNode g => g.Sheet, _ => null };

    private static RangeRef? RefOf(Args a, int i)
    {
        if (i >= a.Count) return null;
        return a.Node(i) switch
        {
            RefNode r => RangeRef.Single(r.Cell),
            RangeNode g => g.Range,
            _ => null,
        };
    }

    public static List<object?> Column(RangeValue r, int c) => Enumerable.Range(0, r.Rows).Select(i => r[i, c]).ToList();
    public static List<object?> Row(RangeValue r, int row) => Enumerable.Range(0, r.Cols).Select(i => r[row, i]).ToList();

    private static object?[,] Slice(RangeValue r, int index, bool row)
    {
        if (row)
        {
            var result = new object?[1, r.Cols];
            for (var c = 0; c < r.Cols; c++) result[0, c] = r[index, c];
            return result;
        }
        var col = new object?[r.Rows, 1];
        for (var i = 0; i < r.Rows; i++) col[i, 0] = r[i, index];
        return col;
    }

    /// <summary>Búsqueda exacta (con comodines en texto) o aproximada (lista ordenada ascendente).</summary>
    public static int Find(List<object?> list, object? value, bool approximate)
    {
        if (!approximate)
        {
            if (value is string pattern && (pattern.Contains('*') || pattern.Contains('?')))
            {
                var regex = Criteria.WildcardRegex(pattern);
                return list.FindIndex(v => v is string s && regex.IsMatch(s));
            }
            return list.FindIndex(v => v is not null && SameKind(v, value) && V.Compare(v, value) == 0);
        }

        // Búsqueda binaria como Excel: último valor ≤ buscado.
        var lo = 0;
        var hi = list.Count - 1;
        var result = -1;
        while (lo <= hi)
        {
            var mid = (lo + hi) / 2;
            var v = list[mid];
            if (v is null || !SameKind(v, value))
            {
                // Saltar celdas de otro tipo hacia la izquierda.
                var k = mid - 1;
                while (k >= lo && (list[k] is null || !SameKind(list[k], value))) k--;
                if (k < lo) { lo = mid + 1; continue; }
                mid = k;
                v = list[mid];
            }
            if (V.Compare(v, value) <= 0)
            {
                result = mid;
                lo = mid + 1;
            }
            else hi = mid - 1;
        }
        return result;
    }

    private static int FindDescending(List<object?> list, object? value)
    {
        var result = -1;
        for (var i = 0; i < list.Count; i++)
        {
            if (list[i] is null || !SameKind(list[i], value)) continue;
            if (V.Compare(list[i], value) >= 0) result = i;
            else break;
        }
        return result;
    }

    /// <summary>modo 0: exacto; -1: exacto o menor; 1: exacto o mayor; 2: comodines.</summary>
    private static int XFind(List<object?> list, object? value, int mode, bool reverse)
    {
        var order = reverse ? Enumerable.Range(0, list.Count).Reverse() : Enumerable.Range(0, list.Count);
        if (mode == 2 && value is string pattern)
        {
            var regex = Criteria.WildcardRegex(pattern);
            foreach (var i in order) if (list[i] is string s && regex.IsMatch(s)) return i;
            return -1;
        }
        var best = -1;
        foreach (var i in order)
        {
            var v = list[i];
            if (v is null || !SameKind(v, value)) continue;
            var cmp = V.Compare(v, value);
            if (cmp == 0) return i;
            if (mode == -1 && cmp < 0 && (best < 0 || V.Compare(v, list[best]) > 0)) best = i;
            if (mode == 1 && cmp > 0 && (best < 0 || V.Compare(v, list[best]) < 0)) best = i;
        }
        return mode == 0 ? -1 : best;
    }

    private static bool SameKind(object? a, object? b) =>
        (a is double && b is double) || (a is string && b is string) || (a is bool && b is bool);
}

internal static class TextFunctions
{
    public static IEnumerable<FunctionDef> Defs()
    {
        const string C = "Texto";
        yield return F("CONCATENATE", "CONCATENAR", 1, 255, C, "CONCATENAR(texto1, [texto2], …)", "Une varios textos.", a =>
            string.Concat(Enumerable.Range(0, a.Count).Select(a.Text)));
        yield return F("CONCAT", "CONCAT", 1, 255, C, "CONCAT(texto1, …)", "Une textos y rangos.", a =>
            string.Concat(a.Values().Select(v => v is CalcError e ? throw Helpers.Err(e) : V.ToText(v))));
        yield return F("TEXTJOIN", "UNIRCADENAS", 3, 255, C, "UNIRCADENAS(delimitador, ignorar_vacías, texto1, …)", "Une textos con un separador.", a =>
        {
            var delimiter = a.Text(0);
            var ignore = a.Bool(1);
            var parts = a.Values(2).Select(v => v is CalcError e ? throw Helpers.Err(e) : V.ToText(v));
            return string.Join(delimiter, ignore ? parts.Where(p => p.Length > 0) : parts);
        });
        yield return F("LEFT", "IZQUIERDA", 1, 2, C, "IZQUIERDA(texto, [núm_caracteres])", "Caracteres del principio.", a =>
        {
            var t = a.Text(0);
            var n = a.Int(1, 1);
            return n < 0 ? CalcError.Value : t[..Math.Min(n, t.Length)];
        });
        yield return F("RIGHT", "DERECHA", 1, 2, C, "DERECHA(texto, [núm_caracteres])", "Caracteres del final.", a =>
        {
            var t = a.Text(0);
            var n = a.Int(1, 1);
            return n < 0 ? CalcError.Value : t[Math.Max(0, t.Length - n)..];
        });
        yield return F("MID", "EXTRAE", 3, 3, C, "EXTRAE(texto, posición_inicial, núm_caracteres)", "Caracteres desde una posición.", a =>
        {
            var t = a.Text(0);
            var start = a.Int(1);
            var n = a.Int(2);
            if (start < 1 || n < 0) return CalcError.Value;
            if (start > t.Length) return "";
            return t.Substring(start - 1, Math.Min(n, t.Length - start + 1));
        });
        yield return F("LEN", "LARGO", 1, 1, C, "LARGO(texto)", "Número de caracteres.", a => (double)a.Text(0).Length);
        yield return F("UPPER", "MAYUSC", 1, 1, C, "MAYUSC(texto)", "Convierte a mayúsculas.", a => a.Text(0).ToUpper(V.Culture));
        yield return F("LOWER", "MINUSC", 1, 1, C, "MINUSC(texto)", "Convierte a minúsculas.", a => a.Text(0).ToLower(V.Culture));
        yield return F("PROPER", "NOMPROPIO", 1, 1, C, "NOMPROPIO(texto)", "Primera letra de cada palabra en mayúscula.", a =>
        {
            var sb = new StringBuilder();
            var start = true;
            foreach (var ch in a.Text(0))
            {
                sb.Append(start ? char.ToUpper(ch, V.Culture) : char.ToLower(ch, V.Culture));
                start = !char.IsLetter(ch);
            }
            return sb.ToString();
        });
        yield return F("TRIM", "ESPACIOS", 1, 1, C, "ESPACIOS(texto)", "Quita espacios sobrantes.", a =>
            string.Join(' ', a.Text(0).Split(' ', StringSplitOptions.RemoveEmptyEntries)));
        yield return F("CLEAN", "LIMPIAR", 1, 1, C, "LIMPIAR(texto)", "Quita caracteres no imprimibles.", a =>
            new string(a.Text(0).Where(ch => ch >= 32).ToArray()));
        yield return F("SUBSTITUTE", "SUSTITUIR", 3, 4, C, "SUSTITUIR(texto, texto_original, texto_nuevo, [núm_de_instancia])", "Reemplaza un texto por otro.", a =>
        {
            var t = a.Text(0);
            var old = a.Text(1);
            var nu = a.Text(2);
            if (old.Length == 0) return t;
            if (a.IsMissing(3)) return t.Replace(old, nu, StringComparison.Ordinal);
            var instance = a.Int(3);
            if (instance < 1) return CalcError.Value;
            var idx = -1;
            for (var i = 0; i < instance; i++)
            {
                idx = t.IndexOf(old, idx + 1, StringComparison.Ordinal);
                if (idx < 0) return t;
            }
            return t[..idx] + nu + t[(idx + old.Length)..];
        });
        yield return F("REPLACE", "REEMPLAZAR", 4, 4, C, "REEMPLAZAR(texto_original, núm_inicial, núm_de_caracteres, texto_nuevo)", "Reemplaza caracteres por posición.", a =>
        {
            var t = a.Text(0);
            var start = a.Int(1);
            var n = a.Int(2);
            if (start < 1 || n < 0) return CalcError.Value;
            var s = Math.Min(start - 1, t.Length);
            return t[..s] + a.Text(3) + t[Math.Min(t.Length, s + n)..];
        });
        yield return F("FIND", "ENCONTRAR", 2, 3, C, "ENCONTRAR(texto_buscado, dentro_del_texto, [núm_inicial])", "Posición de un texto (distingue mayúsculas).", a =>
        {
            var start = a.Int(2, 1);
            var within = a.Text(1);
            if (start < 1 || start > within.Length + 1) return CalcError.Value;
            var i = within.IndexOf(a.Text(0), start - 1, StringComparison.Ordinal);
            return i < 0 ? CalcError.Value : (double)(i + 1);
        });
        yield return F("SEARCH", "HALLAR", 2, 3, C, "HALLAR(texto_buscado, dentro_del_texto, [núm_inicial])", "Posición de un texto (admite comodines).", a =>
        {
            var start = a.Int(2, 1);
            var within = a.Text(1);
            if (start < 1 || start > within.Length + 1) return CalcError.Value;
            var pattern = a.Text(0);
            var regex = Criteria.WildcardRegex(pattern).ToString();
            var inner = regex[1..^1];
            var m = System.Text.RegularExpressions.Regex.Match(within[(start - 1)..], inner, System.Text.RegularExpressions.RegexOptions.IgnoreCase);
            return m.Success ? (double)(m.Index + start) : CalcError.Value;
        });
        yield return F("TEXT", "TEXTO", 2, 2, C, "TEXTO(valor, formato)", "Da formato a un número como texto.", a =>
        {
            var v = a.Scalar(0);
            if (v is string s && !InputParser.TryParseNumber(s, out _, out _)) return s;
            return NumberFormatter.Format(V.ToNumber(v) is double d ? d : v, a.Text(1)).Text;
        });
        yield return F("VALUE", "VALOR", 1, 1, C, "VALOR(texto)", "Convierte texto en número.", a =>
        {
            var v = a.Scalar(0);
            if (v is double) return v;
            var parsed = InputParser.Parse(V.ToText(v), out _);
            return parsed is double ? parsed : CalcError.Value;
        });
        yield return F("NUMBERVALUE", "VALOR.NUMERO", 1, 3, C, "VALOR.NUMERO(texto, [separador_decimal], [separador_grupo])", "Convierte texto en número con separadores indicados.", a =>
        {
            var text = a.Text(0).Replace(a.Text(2, ","), "").Replace(a.Text(1, "."), ".");
            return double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? d : CalcError.Value;
        });
        yield return F("REPT", "REPETIR", 2, 2, C, "REPETIR(texto, núm_de_veces)", "Repite un texto.", a =>
        {
            var n = a.Int(1);
            var text = a.Text(0);
            // El mismo límite que Excel: una celda admite 32 767 caracteres.
            return n < 0 || (long)n * text.Length > 32767 ? CalcError.Value : string.Concat(Enumerable.Repeat(text, n));
        });
        yield return F("CHAR", "CARACTER", 1, 1, C, "CARACTER(número)", "Carácter con ese código.", a =>
        {
            var n = a.Int(0);
            if (n is < 1 or > 255) return CalcError.Value;
            System.Text.Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
            return System.Text.Encoding.GetEncoding(1252).GetString(new[] { (byte)n });
        });
        yield return F("CODE", "CODIGO", 1, 1, C, "CODIGO(texto)", "Código del primer carácter.", a =>
        {
            var t = a.Text(0);
            if (t.Length == 0) return CalcError.Value;
            System.Text.Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
            return (double)System.Text.Encoding.GetEncoding(1252).GetBytes(t[..1])[0];
        });
        yield return F("UNICHAR", "UNICAR", 1, 1, C, "UNICAR(número)", "Carácter Unicode.", a => char.ConvertFromUtf32(a.Int(0)));
        yield return F("UNICODE", "UNICODE", 1, 1, C, "UNICODE(texto)", "Código Unicode del primer carácter.", a =>
            a.Text(0).Length == 0 ? CalcError.Value : (double)char.ConvertToUtf32(a.Text(0), 0));
        yield return F("EXACT", "IGUAL", 2, 2, C, "IGUAL(texto1, texto2)", "Compara textos distinguiendo mayúsculas.", a => a.Text(0) == a.Text(1));
        yield return F("T", "T", 1, 1, C, "T(valor)", "El texto, o vacío si no es texto.", a => a.Scalar(0) as string ?? "");
        yield return F("FIXED", "DECIMAL", 1, 3, C, "DECIMAL(número, [decimales], [no_separar_millares])", "Número con decimales fijos como texto.", a =>
        {
            var d = a.Int(1, 2);
            var value = Helpers.RoundAway(a.Number(0), d);
            var format = (a.Bool(2, false) ? "0" : "#,##0") + (d > 0 ? "." + new string('0', d) : "");
            return value.ToString(format, CultureInfo.InvariantCulture);
        });
        yield return F("DOLLAR", "MONEDA", 1, 2, C, "MONEDA(número, [decimales])", "Número con formato de moneda (RD$).", a =>
        {
            var d = a.Int(1, 2);
            return NumberFormatter.Format(a.Number(0), "\"RD$\"#,##0" + (d > 0 ? "." + new string('0', d) : "")).Text;
        });
    }
}
