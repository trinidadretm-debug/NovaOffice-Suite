using System.Text.RegularExpressions;
using NovaOffice.Calc.Engine.Formulas;

namespace NovaOffice.Calc.Engine.Functions;

public delegate object? CalcFunction(Args args);

/// <summary>Definición de una función: nombres, número de argumentos, ayuda e implementación.</summary>
public sealed record FunctionDef(string English, string Spanish, int MinArgs, int MaxArgs, string Category,
    string Syntax, string Description, CalcFunction Impl, bool Volatile = false);

/// <summary>Catálogo de funciones (en español para el usuario, en inglés para el archivo .xlsx).</summary>
public static class FunctionRegistry
{
    private static readonly Dictionary<string, FunctionDef> ByEnglish = new(StringComparer.OrdinalIgnoreCase);
    private static readonly Dictionary<string, FunctionDef> BySpanish = new(StringComparer.OrdinalIgnoreCase);

    static FunctionRegistry()
    {
        foreach (var def in MathFunctions.Defs().Concat(StatFunctions.Defs()).Concat(LogicalFunctions.Defs())
                     .Concat(LookupFunctions.Defs()).Concat(TextFunctions.Defs()).Concat(DateFunctions.Defs())
                     .Concat(FinancialFunctions.Defs()).Concat(InfoFunctions.Defs()))
        {
            ByEnglish[def.English] = def;
            BySpanish[def.Spanish] = def;
        }
    }

    public static IReadOnlyCollection<FunctionDef> All => ByEnglish.Values;

    public static FunctionDef? Find(string name)
    {
        name = Strip(name);
        return ByEnglish.GetValueOrDefault(name) ?? BySpanish.GetValueOrDefault(name);
    }

    /// <summary>Nombre canónico en inglés (desconocidas: en mayúsculas tal cual, darán #¿NOMBRE?).</summary>
    public static string Canonical(string name) => Find(name)?.English ?? Strip(name).ToUpperInvariant();

    public static string SpanishName(string english) => ByEnglish.GetValueOrDefault(english)?.Spanish ?? english;

    private static string Strip(string name)
    {
        foreach (var prefix in new[] { "_xlfn._xlws.", "_xlfn.", "_xlws." })
            if (name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) return name[prefix.Length..];
        return name;
    }

    /// <summary>Funciones nuevas de Excel que en el archivo llevan el prefijo _xlfn.</summary>
    public static readonly HashSet<string> NeedsXlfnPrefix = new(StringComparer.OrdinalIgnoreCase)
    {
        "XLOOKUP", "XMATCH", "IFS", "SWITCH", "CONCAT", "TEXTJOIN", "MAXIFS", "MINIFS", "IFNA", "DAYS", "XOR",
        "FILTER", "UNIQUE", "SORT", "SEQUENCE", "STDEV.S", "STDEV.P", "VAR.S", "VAR.P", "MODE.SNGL", "RANK.EQ", "PERCENTILE.INC", "QUARTILE.INC", "FLOOR.MATH", "CEILING.MATH",
    };

    /// <summary>Sugerencias para el autocompletado mientras se escribe una fórmula.</summary>
    public static IEnumerable<FunctionDef> Suggest(string prefix) =>
        BySpanish.Values.Where(d => d.Spanish.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
            .OrderBy(d => d.Spanish.Length).ThenBy(d => d.Spanish).Take(12);

    internal static FunctionDef F(string en, string es, int min, int max, string category, string syntax, string description,
        CalcFunction impl, bool isVolatile = false) => new(en, es, min, max, category, syntax, description, impl, isVolatile);
}

/// <summary>Acceso a los argumentos de una función con las conversiones de Excel.</summary>
public sealed class Args
{
    private readonly EvalContext _ctx;
    private readonly IReadOnlyList<Node> _nodes;
    private readonly object?[] _cache;
    private readonly bool[] _evaluated;

    public Args(EvalContext ctx, IReadOnlyList<Node> nodes)
    {
        _ctx = ctx;
        _nodes = nodes;
        _cache = new object?[nodes.Count];
        _evaluated = new bool[nodes.Count];
    }

    public EvalContext Context => _ctx;
    public int Count => _nodes.Count;
    /// <summary>Nodo del argumento (un nombre definido se sustituye por lo que representa).</summary>
    public Node Node(int i) => _nodes[i] is NameNode n && _ctx.Engine.Workbook.FindName(n.Name, _ctx.Sheet) is { } name ? name.Formula : _nodes[i];

    public static CalcErrorException Error(CalcError e) => new(e);

    public bool IsMissing(int i) => i >= Count || Raw(i) is Missing;

    /// <summary>Valor evaluado tal cual (puede ser un rango o un error).</summary>
    public object? Raw(int i)
    {
        if (i >= Count) return Missing.Value;
        if (!_evaluated[i])
        {
            _cache[i] = _ctx.Evaluate(_nodes[i]);
            _evaluated[i] = true;
        }
        return _cache[i];
    }

    /// <summary>Valor simple (un rango se reduce por intersección implícita). Lanza si es un error.</summary>
    public object? Scalar(int i)
    {
        var v = Raw(i);
        if (v is RangeValue r) v = Evaluator.Intersect(r, _ctx);
        if (v is CalcError e) throw Error(e);
        return v is Missing ? null : v;
    }

    public double Number(int i)
    {
        var n = V.ToNumber(Scalar(i));
        return n is CalcError e ? throw Error(e) : (double)n;
    }

    public double Number(int i, double fallback) => IsMissing(i) ? fallback : Number(i);

    public int Int(int i) => (int)Math.Truncate(Number(i));
    public int Int(int i, int fallback) => IsMissing(i) ? fallback : Int(i);

    public string Text(int i) => V.ToText(Scalar(i));
    public string Text(int i, string fallback) => IsMissing(i) ? fallback : Text(i);

    public bool Bool(int i)
    {
        var b = V.ToBool(Scalar(i));
        return b is CalcError e ? throw Error(e) : (bool)b;
    }

    public bool Bool(int i, bool fallback) => IsMissing(i) ? fallback : Bool(i);

    /// <summary>El argumento como rango (un valor suelto se trata como rango de 1×1).</summary>
    public RangeValue Range(int i)
    {
        var v = Raw(i);
        if (v is RangeValue r) return r;
        if (v is CalcError e) throw Error(e);
        return new RangeValue(new[,] { { v is Missing ? null : v } });
    }

    /// <summary>
    /// Números de todos los argumentos desde <paramref name="from"/>: en rangos se ignoran texto, lógicos y
    /// blancos; los valores escritos directamente se convierten (texto no numérico → #¡VALOR!).
    /// </summary>
    public IEnumerable<double> Numbers(int from = 0, int to = int.MaxValue)
    {
        for (var i = from; i < Math.Min(Count, to); i++)
        {
            var v = Raw(i);
            if (v is Missing) continue;
            if (v is RangeValue r)
            {
                foreach (var x in r.Flatten())
                {
                    if (x is CalcError e) throw Error(e);
                    if (x is double d) yield return d;
                }
            }
            else
            {
                var n = V.ToNumber(v);
                if (n is CalcError e) throw Error(e);
                yield return (double)n;
            }
        }
    }

    /// <summary>Todos los valores (aplanados) desde <paramref name="from"/>, incluidos blancos de rangos.</summary>
    public IEnumerable<object?> Values(int from = 0)
    {
        for (var i = from; i < Count; i++)
        {
            var v = Raw(i);
            if (v is Missing) continue;
            if (v is RangeValue r) foreach (var x in r.Flatten()) yield return x;
            else yield return v;
        }
    }
}

/// <summary>Criterios de SUMAR.SI, CONTAR.SI…: "&gt;5", "&lt;&gt;texto", "=a*", 10, "ab?".</summary>
public static class Criteria
{
    public static Func<object?, bool> Build(object? criterion)
    {
        if (criterion is RangeValue r) criterion = r.Rows > 0 && r.Cols > 0 ? r[0, 0] : null;
        if (criterion is double or bool) return v => v is not null && V.Compare(v, criterion) == 0 && SameKind(v, criterion);
        var text = V.ToText(criterion);

        string op = "=";
        foreach (var candidate in new[] { "<>", ">=", "<=", "=", ">", "<" })
        {
            if (text.StartsWith(candidate, StringComparison.Ordinal))
            {
                op = candidate;
                text = text[candidate.Length..];
                break;
            }
        }

        object target = InputParser.TryParseNumber(text, out var number, out _) ? number
            : text.Equals("VERDADERO", StringComparison.OrdinalIgnoreCase) || text.Equals("TRUE", StringComparison.OrdinalIgnoreCase) ? true
            : text.Equals("FALSO", StringComparison.OrdinalIgnoreCase) || text.Equals("FALSE", StringComparison.OrdinalIgnoreCase) ? false
            : text;

        if (target is string pattern && (op is "=" or "<>"))
        {
            if (pattern.Length == 0)
                return op == "=" ? v => v is null || v is string { Length: 0 } : v => v is not null && v is not string { Length: 0 };
            var regex = WildcardRegex(pattern);
            return op == "=" ? v => v is string s && regex.IsMatch(s) : v => !(v is string s && regex.IsMatch(s));
        }

        return v =>
        {
            if (v is CalcError) return false;
            if (op == "<>") return v is null || !(SameKind(v, target) && V.Compare(v, target) == 0);
            if (v is null || !SameKind(v, target)) return false;
            var cmp = V.Compare(v, target);
            return op switch { "=" => cmp == 0, ">" => cmp > 0, "<" => cmp < 0, ">=" => cmp >= 0, _ => cmp <= 0 };
        };
    }

    private static bool SameKind(object? a, object? b) =>
        (a is double && b is double) || (a is string && b is string) || (a is bool && b is bool);

    public static Regex WildcardRegex(string pattern)
    {
        var sb = new System.Text.StringBuilder("^");
        for (var i = 0; i < pattern.Length; i++)
        {
            var c = pattern[i];
            if (c == '~' && i + 1 < pattern.Length) { sb.Append(Regex.Escape(pattern[++i].ToString())); continue; }
            sb.Append(c switch { '*' => ".*", '?' => ".", _ => Regex.Escape(c.ToString()) });
        }
        sb.Append('$');
        return new Regex(sb.ToString(), RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Singleline | RegexOptions.NonBacktracking);
    }
}
