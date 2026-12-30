using System.Globalization;

namespace NovaOffice.Calc.Engine;

public enum ErrorType { Null, Div0, Value, Ref, Name, Num, NA, Circular, Spill, Calc }

/// <summary>Valor de error (#¡DIV/0!, #N/A…). Se muestra como en Excel en español.</summary>
public sealed record CalcError(ErrorType Type)
{
    public static readonly CalcError Div0 = new(ErrorType.Div0);
    public static readonly CalcError Value = new(ErrorType.Value);
    public static readonly CalcError Ref = new(ErrorType.Ref);
    public static readonly CalcError Name = new(ErrorType.Name);
    public static readonly CalcError Num = new(ErrorType.Num);
    public static readonly CalcError NA = new(ErrorType.NA);
    public static readonly CalcError Null = new(ErrorType.Null);
    public static readonly CalcError Circular = new(ErrorType.Circular);
    /// <summary>El resultado de una fórmula matricial no cabe: hay celdas ocupadas.</summary>
    public static readonly CalcError Spill = new(ErrorType.Spill);
    /// <summary>La fórmula matricial no devolvió ningún dato.</summary>
    public static readonly CalcError Calc = new(ErrorType.Calc);

    /// <summary>Texto en español (como lo muestra Excel en español).</summary>
    public string Display => Type switch
    {
        ErrorType.Div0 => "#¡DIV/0!",
        ErrorType.Value => "#¡VALOR!",
        ErrorType.Ref => "#¡REF!",
        ErrorType.Name => "#¿NOMBRE?",
        ErrorType.Num => "#¡NUM!",
        ErrorType.NA => "#N/D",
        ErrorType.Null => "#¡NULO!",
        ErrorType.Spill => "#¡DESBORDAMIENTO!",
        ErrorType.Calc => "#¡CALC!",
        _ => "#CIRC!",
    };

    /// <summary>Código que se guarda en .xlsx.</summary>
    public string Code => Type switch
    {
        ErrorType.Div0 => "#DIV/0!",
        ErrorType.Value => "#VALUE!",
        ErrorType.Ref => "#REF!",
        ErrorType.Name => "#NAME?",
        ErrorType.Num => "#NUM!",
        ErrorType.NA => "#N/A",
        ErrorType.Null => "#NULL!",
        ErrorType.Spill or ErrorType.Calc => "#VALUE!",
        _ => "#REF!",
    };

    public static CalcError? FromCode(string text) => text.ToUpperInvariant() switch
    {
        "#DIV/0!" or "#¡DIV/0!" => Div0,
        "#VALUE!" or "#¡VALOR!" => Value,
        "#REF!" or "#¡REF!" => Ref,
        "#NAME?" or "#¿NOMBRE?" => Name,
        "#NUM!" or "#¡NUM!" => Num,
        "#N/A" or "#N/D" => NA,
        "#NULL!" or "#¡NULO!" => Null,
        "#SPILL!" or "#¡DESBORDAMIENTO!" => Spill,
        "#CALC!" or "#¡CALC!" => Calc,
        _ => null,
    };

    public override string ToString() => Display;
}

/// <summary>Bloque de valores de un rango evaluado (filas × columnas).</summary>
public sealed class RangeValue
{
    public RangeValue(object?[,] values, RangeRef? source = null, Worksheet? sheet = null)
    {
        Values = values;
        Source = source;
        Sheet = sheet;
    }

    public object?[,] Values { get; }
    public RangeRef? Source { get; }
    public Worksheet? Sheet { get; }
    public int Rows => Values.GetLength(0);
    public int Cols => Values.GetLength(1);
    public object? this[int r, int c] => Values[r, c];

    public IEnumerable<object?> Flatten()
    {
        for (var r = 0; r < Rows; r++)
        for (var c = 0; c < Cols; c++)
            yield return Values[r, c];
    }
}

/// <summary>Conversiones y comparaciones entre valores con las reglas de Excel.</summary>
public static class V
{
    public static readonly CultureInfo Culture = CultureInfo.GetCultureInfo("es-DO");

    public static bool IsNumber(object? v) => v is double;
    public static bool IsBlank(object? v) => v is null;

    /// <summary>Convierte a número; el texto numérico se acepta, el blanco vale 0.</summary>
    public static object ToNumber(object? v) => v switch
    {
        null => 0d,
        double d => d,
        bool b => b ? 1d : 0d,
        CalcError e => e,
        string s when s.Length == 0 => 0d,
        string s when InputParser.TryParseNumber(s, out var n, out _) => n,
        RangeValue r when r.Rows >= 1 && r.Cols >= 1 => ToNumber(r[0, 0]),
        _ => CalcError.Value,
    };

    public static object ToBool(object? v) => v switch
    {
        null => false,
        bool b => b,
        double d => d != 0,
        CalcError e => e,
        string s when s.Equals("VERDADERO", StringComparison.OrdinalIgnoreCase) || s.Equals("TRUE", StringComparison.OrdinalIgnoreCase) => true,
        string s when s.Equals("FALSO", StringComparison.OrdinalIgnoreCase) || s.Equals("FALSE", StringComparison.OrdinalIgnoreCase) => false,
        RangeValue r when r.Rows >= 1 && r.Cols >= 1 => ToBool(r[0, 0]),
        _ => CalcError.Value,
    };

    public static string ToText(object? v) => v switch
    {
        null => "",
        string s => s,
        bool b => b ? "VERDADERO" : "FALSO",
        double d => FormatGeneral(d),
        CalcError e => e.Display,
        RangeValue r when r.Rows >= 1 && r.Cols >= 1 => ToText(r[0, 0]),
        _ => v.ToString() ?? "",
    };

    /// <summary>Formato "General": hasta 11 cifras significativas, sin ceros finales.</summary>
    public static string FormatGeneral(double d)
    {
        if (double.IsNaN(d) || double.IsInfinity(d)) return "#¡NUM!";
        if (d == Math.Floor(d) && Math.Abs(d) < 1e11) return d.ToString("0", Culture);
        var abs = Math.Abs(d);
        if (abs >= 1e11 || abs < 1e-9) return d.ToString("0.#####E+00", Culture);
        return Math.Round(d, Math.Max(0, 10 - (int)Math.Floor(Math.Log10(abs)))).ToString("0.##########", Culture);
    }

    /// <summary>Comparación de Excel: números &lt; texto &lt; lógicos; texto sin distinguir mayúsculas.</summary>
    public static int Compare(object? a, object? b)
    {
        static int Rank(object? x) => x switch { double or null => 0, string => 1, bool => 2, _ => 3 };
        if (a is null && b is string) a = "";
        if (b is null && a is string) b = "";
        var ra = Rank(a);
        var rb = Rank(b);
        if (ra != rb) return ra.CompareTo(rb);
        return (a, b) switch
        {
            (null, null) => 0,
            (double x, double y) => x.CompareTo(y),
            (null, double y) => 0d.CompareTo(y),
            (double x, null) => x.CompareTo(0d),
            (string x, string y) => string.Compare(x, y, Culture, CompareOptions.IgnoreCase),
            (bool x, bool y) => x.CompareTo(y),
            _ => 0,
        };
    }

    public static bool AreEqual(object? a, object? b) => Compare(a, b) == 0;

    /// <summary>Primer error encontrado, si lo hay.</summary>
    public static CalcError? FirstError(params object?[] values) => values.OfType<CalcError>().FirstOrDefault();

    public static object Number(double d) => double.IsNaN(d) || double.IsInfinity(d) ? CalcError.Num : d;
}
