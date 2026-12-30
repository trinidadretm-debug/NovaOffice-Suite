using NovaOffice.Calc.Engine.Formulas;
using static NovaOffice.Calc.Engine.Functions.FunctionRegistry;

namespace NovaOffice.Calc.Engine.Functions;

internal static class Helpers
{
    public static CalcErrorException Err(CalcError e) => new(e);

    /// <summary>Pares (rango de criterio, criterio) de las funciones *.SI.CONJUNTO.</summary>
    public static bool[] Mask(Args a, int start, int rows, int cols)
    {
        var mask = Enumerable.Repeat(true, rows * cols).ToArray();
        for (var i = start; i + 1 < a.Count; i += 2)
        {
            var range = a.Range(i);
            if (range.Rows != rows || range.Cols != cols) throw Err(CalcError.Value);
            var test = Criteria.Build(a.Scalar(i + 1));
            var k = 0;
            foreach (var v in range.Flatten())
            {
                if (!test(v)) mask[k] = false;
                k++;
            }
        }
        return mask;
    }

    public static IEnumerable<double> MaskedNumbers(RangeValue values, bool[] mask)
    {
        var k = 0;
        foreach (var v in values.Flatten())
        {
            if (mask[k++] && v is double d) yield return d;
        }
    }

    public static double Variance(IReadOnlyList<double> xs, bool sample)
    {
        if (xs.Count < (sample ? 2 : 1)) throw Err(CalcError.Div0);
        var mean = xs.Average();
        return xs.Sum(x => (x - mean) * (x - mean)) / (xs.Count - (sample ? 1 : 0));
    }

    public static double Percentile(List<double> xs, double p)
    {
        if (xs.Count == 0 || p < 0 || p > 1) throw Err(CalcError.Num);
        xs.Sort();
        var rank = p * (xs.Count - 1);
        var lo = (int)Math.Floor(rank);
        var hi = Math.Min(lo + 1, xs.Count - 1);
        return xs[lo] + (rank - lo) * (xs[hi] - xs[lo]);
    }

    public static double RoundAway(double value, int digits)
    {
        // En decimal, no en binario: 1.005 es 1.00499999… como double, pero el usuario ve (y Excel redondea) 1.005.
        if (Math.Abs(value) < 1e15 && digits is >= -15 and <= 15)
        {
            var exact = (decimal)value;
            if (digits >= 0) return (double)Math.Round(exact, digits, MidpointRounding.AwayFromZero);
            var unit = (decimal)Math.Pow(10, -digits);
            return (double)(Math.Round(exact / unit, 0, MidpointRounding.AwayFromZero) * unit);
        }
        if (digits > 15) return value;
        var factor = Math.Pow(10, digits);
        return factor == 0 ? 0 : Math.Round(value * factor, MidpointRounding.AwayFromZero) / factor;
    }

    /// <summary>
    /// Rango de suma de SUMAR.SI/PROMEDIO.SI: como en Excel sólo cuenta su primera celda y toma el tamaño del
    /// rango de criterio.
    /// </summary>
    public static RangeValue Aligned(Args a, int index, RangeValue criteria)
    {
        var (sheet, first) = a.Node(index) switch
        {
            RefNode r => (r.Sheet, r.Cell),
            RangeNode { WholeColumns: false } g => (g.Sheet, g.Range.TopLeft),
            _ => (null, new CellRef(-1, -1)),
        };
        if (!first.IsValid) return a.Range(index);
        return a.Context.ReadRange(a.Context.SheetFor(sheet), new RangeRef(first.Row, first.Col,
            Math.Min(CellRef.MaxRows, first.Row + criteria.Rows) - 1, Math.Min(CellRef.MaxCols, first.Col + criteria.Cols) - 1));
    }
}

internal static class MathFunctions
{
    public static IEnumerable<FunctionDef> Defs()
    {
        const string C = "Matemáticas";
        yield return F("SUM", "SUMA", 1, 255, C, "SUMA(número1, [número2], …)", "Suma todos los números.", a => a.Numbers().Sum());
        yield return F("PRODUCT", "PRODUCTO", 1, 255, C, "PRODUCTO(número1, …)", "Multiplica todos los números.", a => a.Numbers().Aggregate(1d, (x, y) => x * y));
        yield return F("SUMPRODUCT", "SUMAPRODUCTO", 1, 255, C, "SUMAPRODUCTO(matriz1, [matriz2], …)", "Suma los productos de los elementos correspondientes.", SumProduct);
        yield return F("SUMIF", "SUMAR.SI", 2, 3, C, "SUMAR.SI(rango, criterio, [rango_suma])", "Suma las celdas que cumplen un criterio.", a =>
        {
            var range = a.Range(0);
            var sum = a.IsMissing(2) ? range : Helpers.Aligned(a, 2, range);
            var test = Criteria.Build(a.Scalar(1));
            double total = 0;
            for (var r = 0; r < range.Rows; r++)
            for (var c = 0; c < range.Cols; c++)
                if (test(range[r, c]) && r < sum.Rows && c < sum.Cols && sum[r, c] is double d) total += d;
            return total;
        });
        yield return F("SUMIFS", "SUMAR.SI.CONJUNTO", 3, 255, C, "SUMAR.SI.CONJUNTO(rango_suma, rango_criterios1, criterio1, …)", "Suma las celdas que cumplen varios criterios.", a =>
        {
            var values = a.Range(0);
            return Helpers.MaskedNumbers(values, Helpers.Mask(a, 1, values.Rows, values.Cols)).Sum();
        });
        yield return F("SUMSQ", "SUMA.CUADRADOS", 1, 255, C, "SUMA.CUADRADOS(número1, …)", "Suma de los cuadrados.", a => a.Numbers().Sum(x => x * x));
        yield return F("ROUND", "REDONDEAR", 2, 2, C, "REDONDEAR(número, núm_decimales)", "Redondea al número de decimales indicado.", a => Helpers.RoundAway(a.Number(0), a.Int(1)));
        yield return F("ROUNDUP", "REDONDEAR.MAS", 2, 2, C, "REDONDEAR.MAS(número, núm_decimales)", "Redondea alejándose de cero.", a =>
        {
            var f = Math.Pow(10, a.Int(1));
            var x = a.Number(0) * f;
            return (x >= 0 ? Math.Ceiling(Math.Round(x, 9)) : Math.Floor(Math.Round(x, 9))) / f;
        });
        yield return F("ROUNDDOWN", "REDONDEAR.MENOS", 2, 2, C, "REDONDEAR.MENOS(número, núm_decimales)", "Redondea hacia cero.", a =>
        {
            var f = Math.Pow(10, a.Int(1));
            return Math.Truncate(Math.Round(a.Number(0) * f, 9)) / f;
        });
        yield return F("INT", "ENTERO", 1, 1, C, "ENTERO(número)", "Redondea hacia abajo al entero.", a => Math.Floor(a.Number(0)));
        yield return F("TRUNC", "TRUNCAR", 1, 2, C, "TRUNCAR(número, [núm_decimales])", "Quita los decimales.", a =>
        {
            var f = Math.Pow(10, a.Int(1, 0));
            return Math.Truncate(a.Number(0) * f) / f;
        });
        yield return F("ABS", "ABS", 1, 1, C, "ABS(número)", "Valor absoluto.", a => Math.Abs(a.Number(0)));
        yield return F("SQRT", "RAIZ", 1, 1, C, "RAIZ(número)", "Raíz cuadrada.", a => a.Number(0) < 0 ? CalcError.Num : Math.Sqrt(a.Number(0)));
        yield return F("POWER", "POTENCIA", 2, 2, C, "POTENCIA(número, potencia)", "Eleva a una potencia.", a => V.Number(Math.Pow(a.Number(0), a.Number(1))));
        yield return F("MOD", "RESIDUO", 2, 2, C, "RESIDUO(número, divisor)", "Resto de la división (con el signo del divisor).", a =>
        {
            var d = a.Number(1);
            if (d == 0) return CalcError.Div0;
            var n = a.Number(0);
            return n - d * Math.Floor(n / d);
        });
        yield return F("QUOTIENT", "COCIENTE", 2, 2, C, "COCIENTE(numerador, denominador)", "Parte entera de una división.", a =>
            a.Number(1) == 0 ? CalcError.Div0 : Math.Truncate(a.Number(0) / a.Number(1)));
        yield return F("PI", "PI", 0, 0, C, "PI()", "El número π.", _ => Math.PI);
        yield return F("RAND", "ALEATORIO", 0, 0, C, "ALEATORIO()", "Número aleatorio entre 0 y 1.", a => a.Context.Engine.Random.NextDouble(), isVolatile: true);
        yield return F("RANDBETWEEN", "ALEATORIO.ENTRE", 2, 2, C, "ALEATORIO.ENTRE(inferior, superior)", "Entero aleatorio entre dos valores.", a =>
        {
            var lo = (int)Math.Ceiling(a.Number(0));
            var hi = (int)Math.Floor(a.Number(1));
            return hi < lo ? CalcError.Num : (double)a.Context.Engine.Random.Next(lo, hi + 1);
        }, isVolatile: true);
        yield return F("SIGN", "SIGNO", 1, 1, C, "SIGNO(número)", "1, 0 o -1 según el signo.", a => (double)Math.Sign(a.Number(0)));
        yield return F("EXP", "EXP", 1, 1, C, "EXP(número)", "e elevado a un número.", a => V.Number(Math.Exp(a.Number(0))));
        yield return F("LN", "LN", 1, 1, C, "LN(número)", "Logaritmo natural.", a => a.Number(0) <= 0 ? CalcError.Num : Math.Log(a.Number(0)));
        yield return F("LOG", "LOG", 1, 2, C, "LOG(número, [base])", "Logaritmo en la base indicada (10 por defecto).", a =>
        {
            var n = a.Number(0);
            var b = a.Number(1, 10);
            return n <= 0 || b <= 0 || b == 1 ? CalcError.Num : Math.Log(n) / Math.Log(b);
        });
        yield return F("LOG10", "LOG10", 1, 1, C, "LOG10(número)", "Logaritmo en base 10.", a => a.Number(0) <= 0 ? CalcError.Num : Math.Log10(a.Number(0)));
        yield return F("SIN", "SENO", 1, 1, C, "SENO(ángulo)", "Seno (en radianes).", a => Math.Sin(a.Number(0)));
        yield return F("COS", "COS", 1, 1, C, "COS(ángulo)", "Coseno (en radianes).", a => Math.Cos(a.Number(0)));
        yield return F("TAN", "TAN", 1, 1, C, "TAN(ángulo)", "Tangente (en radianes).", a => Math.Tan(a.Number(0)));
        yield return F("ASIN", "ASENO", 1, 1, C, "ASENO(número)", "Arco seno.", a => Math.Abs(a.Number(0)) > 1 ? CalcError.Num : Math.Asin(a.Number(0)));
        yield return F("ACOS", "ACOS", 1, 1, C, "ACOS(número)", "Arco coseno.", a => Math.Abs(a.Number(0)) > 1 ? CalcError.Num : Math.Acos(a.Number(0)));
        yield return F("ATAN", "ATAN", 1, 1, C, "ATAN(número)", "Arco tangente.", a => Math.Atan(a.Number(0)));
        yield return F("ATAN2", "ATAN2", 2, 2, C, "ATAN2(x, y)", "Arco tangente de las coordenadas.", a =>
            a.Number(0) == 0 && a.Number(1) == 0 ? CalcError.Div0 : Math.Atan2(a.Number(1), a.Number(0)));
        yield return F("DEGREES", "GRADOS", 1, 1, C, "GRADOS(ángulo)", "Convierte radianes a grados.", a => a.Number(0) * 180 / Math.PI);
        yield return F("RADIANS", "RADIANES", 1, 1, C, "RADIANES(ángulo)", "Convierte grados a radianes.", a => a.Number(0) * Math.PI / 180);
        yield return F("FACT", "FACT", 1, 1, C, "FACT(número)", "Factorial.", a =>
        {
            var n = Math.Floor(a.Number(0));
            if (n < 0 || n > 170) return CalcError.Num;
            double r = 1;
            for (var i = 2; i <= n; i++) r *= i;
            return r;
        });
        yield return F("GCD", "M.C.D", 1, 255, C, "M.C.D(número1, …)", "Máximo común divisor.", a =>
            a.Numbers().Select(x => (long)Math.Floor(x)).Aggregate(0L, Gcd));
        yield return F("LCM", "M.C.M", 1, 255, C, "M.C.M(número1, …)", "Mínimo común múltiplo.", a =>
            a.Numbers().Select(x => (long)Math.Floor(x)).Aggregate(1L, (x, y) => x == 0 || y == 0 ? 0 : x / Gcd(x, y) * y));
        yield return F("EVEN", "REDONDEA.PAR", 1, 1, C, "REDONDEA.PAR(número)", "Redondea al par superior.", a =>
        {
            var n = a.Number(0);
            var r = Math.Ceiling(Math.Abs(n) / 2) * 2;
            return n < 0 ? -r : r;
        });
        yield return F("ODD", "REDONDEA.IMPAR", 1, 1, C, "REDONDEA.IMPAR(número)", "Redondea al impar superior.", a =>
        {
            var n = a.Number(0);
            var r = Math.Ceiling((Math.Abs(n) - 1) / 2) * 2 + 1;
            if (Math.Abs(n) == 0) r = 1;
            return n < 0 ? -r : r;
        });
        yield return F("CEILING", "MULTIPLO.SUPERIOR", 1, 2, C, "MULTIPLO.SUPERIOR(número, cifra_significativa)", "Redondea hacia arriba al múltiplo.", a => Ceiling(a.Number(0), a.Number(1, 1)));
        yield return F("CEILING.MATH", "MULTIPLO.SUPERIOR.MAT", 1, 3, C, "MULTIPLO.SUPERIOR.MAT(número, [cifra])", "Redondea hacia arriba al múltiplo.", a => Ceiling(a.Number(0), Math.Abs(a.Number(1, 1))));
        yield return F("FLOOR", "MULTIPLO.INFERIOR", 1, 2, C, "MULTIPLO.INFERIOR(número, cifra_significativa)", "Redondea hacia abajo al múltiplo.", a => Floor(a.Number(0), a.Number(1, 1)));
        yield return F("FLOOR.MATH", "MULTIPLO.INFERIOR.MAT", 1, 3, C, "MULTIPLO.INFERIOR.MAT(número, [cifra])", "Redondea hacia abajo al múltiplo.", a => Floor(a.Number(0), Math.Abs(a.Number(1, 1))));
        yield return F("MROUND", "REDOND.MULT", 2, 2, C, "REDOND.MULT(número, múltiplo)", "Redondea al múltiplo más cercano.", a =>
        {
            var m = a.Number(1);
            if (m == 0) return 0d;
            if (Math.Sign(m) != Math.Sign(a.Number(0)) && a.Number(0) != 0) return CalcError.Num;
            return Math.Round(a.Number(0) / m, MidpointRounding.AwayFromZero) * m;
        });
        yield return F("COMBIN", "COMBINAT", 2, 2, C, "COMBINAT(número, tamaño)", "Número de combinaciones.", a => Combin(a.Number(0), a.Number(1)));
        yield return F("PERMUT", "PERMUTACIONES", 2, 2, C, "PERMUTACIONES(número, tamaño)", "Número de permutaciones.", a =>
        {
            var n = Math.Floor(a.Number(0));
            var k = Math.Floor(a.Number(1));
            if (k < 0 || n < k) return CalcError.Num;
            double r = 1;
            for (var i = 0; i < k; i++) r *= n - i;
            return r;
        });
        yield return F("ROMAN", "NUMERO.ROMANO", 1, 2, C, "NUMERO.ROMANO(número)", "Convierte a número romano.", a => Roman(a.Int(0)));
        yield return F("SUBTOTAL", "SUBTOTALES", 2, 255, C, "SUBTOTALES(núm_función, ref1, …)", "Subtotal (1=PROMEDIO, 2=CONTAR, 3=CONTARA, 4=MAX, 5=MIN, 9=SUMA…).", Subtotal);
    }

    private static long Gcd(long a, long b)
    {
        a = Math.Abs(a); b = Math.Abs(b);
        while (b != 0) (a, b) = (b, a % b);
        return a;
    }

    private static object Ceiling(double n, double s) =>
        s == 0 ? 0d : n > 0 && s < 0 ? CalcError.Num : Math.Ceiling(Math.Round(n / s, 9)) * s;

    private static object Floor(double n, double s) =>
        s == 0 ? (n == 0 ? 0d : CalcError.Div0) : n > 0 && s < 0 ? CalcError.Num : Math.Floor(Math.Round(n / s, 9)) * s;

    internal static object Combin(double nn, double kk)
    {
        var n = Math.Floor(nn);
        var k = Math.Floor(kk);
        if (k < 0 || n < k) return CalcError.Num;
        double r = 1;
        for (var i = 1; i <= k; i++) r = r * (n - k + i) / i;
        return Math.Round(r);
    }

    private static object Roman(int n)
    {
        if (n is < 0 or > 3999) return CalcError.Value;
        var map = new[] { (1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I") };
        var sb = new System.Text.StringBuilder();
        foreach (var (value, text) in map)
            while (n >= value) { sb.Append(text); n -= value; }
        return sb.ToString();
    }

    private static object? SumProduct(Args a)
    {
        var ranges = Enumerable.Range(0, a.Count).Select(a.Range).ToList();
        var rows = ranges[0].Rows;
        var cols = ranges[0].Cols;
        if (ranges.Any(r => r.Rows != rows || r.Cols != cols)) return CalcError.Value;
        double total = 0;
        for (var r = 0; r < rows; r++)
        for (var c = 0; c < cols; c++)
        {
            double product = 1;
            foreach (var range in ranges)
            {
                var v = range[r, c];
                if (v is CalcError e) return e;
                product *= v switch { double d => d, bool b => b ? 1 : 0, _ => 0 };
            }
            total += product;
        }
        return total;
    }

    private static object? Subtotal(Args a)
    {
        // 1-11 omiten las filas que oculta el filtro; 101-111, también las ocultadas a mano.
        var code = a.Int(0);
        var skipAllHidden = code > 100;
        code %= 100;
        var values = Visible(a, skipAllHidden).ToList();
        if (code != 3 && values.OfType<CalcError>().FirstOrDefault() is { } error) return error;
        var nums = values.OfType<double>().ToList();
        return code switch
        {
            1 => nums.Count == 0 ? CalcError.Div0 : nums.Average(),
            2 => (double)nums.Count,
            3 => (double)values.Count(v => v is not null),
            4 => nums.Count == 0 ? 0d : nums.Max(),
            5 => nums.Count == 0 ? 0d : nums.Min(),
            6 => nums.Aggregate(1d, (x, y) => x * y),
            7 => Math.Sqrt(Helpers.Variance(nums, true)),
            8 => Math.Sqrt(Helpers.Variance(nums, false)),
            9 => nums.Sum(),
            10 => Helpers.Variance(nums, true),
            11 => Helpers.Variance(nums, false),
            _ => CalcError.Value,
        };
    }

    /// <summary>Valores que cuentan para SUBTOTALES: sin filas ocultas ni celdas que ya son otro subtotal.</summary>
    private static IEnumerable<object?> Visible(Args a, bool skipAllHidden)
    {
        for (var i = 1; i < a.Count; i++)
        {
            var node = a.Node(i);
            RangeValue block;
            RangeRef source;
            Worksheet sheet;
            if (node is RefNode r)
            {
                sheet = a.Context.SheetFor(r.Sheet);
                source = RangeRef.Single(r.Cell);
                block = new RangeValue(new[,] { { a.Raw(i) } });
            }
            else if (a.Raw(i) is RangeValue { Source: { } s, Sheet: { } own } rv) (block, source, sheet) = (rv, s, own);
            else
            {
                foreach (var v in a.Range(i).Flatten()) yield return v;
                continue;
            }
            for (var row = 0; row < block.Rows; row++)
            {
                var at = source.Row1 + row;
                if (sheet.HiddenRows.Contains(at) && (skipAllHidden || (sheet.Filter is { } f && at > f.Range.Row1 && at <= f.Range.Row2))) continue;
                for (var col = 0; col < block.Cols; col++)
                {
                    if (sheet.Get(new CellRef(at, source.Col1 + col))?.Formula is { } formula &&
                        FormulaTransform.Descendants(formula).Any(n => n is FuncNode { Name: "SUBTOTAL" })) continue;
                    yield return block[row, col];
                }
            }
        }
    }
}

internal static class StatFunctions
{
    public static IEnumerable<FunctionDef> Defs()
    {
        const string C = "Estadística";
        yield return F("AVERAGE", "PROMEDIO", 1, 255, C, "PROMEDIO(número1, …)", "Media aritmética.", a =>
        {
            var n = a.Numbers().ToList();
            return n.Count == 0 ? CalcError.Div0 : n.Average();
        });
        yield return F("AVERAGEA", "PROMEDIOA", 1, 255, C, "PROMEDIOA(valor1, …)", "Media contando texto como 0 y VERDADERO como 1.", a =>
        {
            var n = a.Values().Where(v => v is not null).Select(v => v switch { double d => d, bool b => b ? 1d : 0d, CalcError e => throw Helpers.Err(e), _ => 0d }).ToList();
            return n.Count == 0 ? CalcError.Div0 : n.Average();
        });
        yield return F("AVERAGEIF", "PROMEDIO.SI", 2, 3, C, "PROMEDIO.SI(rango, criterio, [rango_promedio])", "Media de las celdas que cumplen un criterio.", a =>
        {
            var range = a.Range(0);
            var avg = a.IsMissing(2) ? range : Helpers.Aligned(a, 2, range);
            var test = Criteria.Build(a.Scalar(1));
            var list = new List<double>();
            for (var r = 0; r < range.Rows; r++)
            for (var c = 0; c < range.Cols; c++)
                if (test(range[r, c]) && r < avg.Rows && c < avg.Cols && avg[r, c] is double d) list.Add(d);
            return list.Count == 0 ? CalcError.Div0 : list.Average();
        });
        yield return F("AVERAGEIFS", "PROMEDIO.SI.CONJUNTO", 3, 255, C, "PROMEDIO.SI.CONJUNTO(rango_promedio, rango_criterios1, criterio1, …)", "Media con varios criterios.", a =>
        {
            var values = a.Range(0);
            var list = Helpers.MaskedNumbers(values, Helpers.Mask(a, 1, values.Rows, values.Cols)).ToList();
            return list.Count == 0 ? CalcError.Div0 : list.Average();
        });
        yield return F("COUNT", "CONTAR", 1, 255, C, "CONTAR(valor1, …)", "Cuenta las celdas con números.", a =>
            (double)a.Values().Count(v => v is double));
        yield return F("COUNTA", "CONTARA", 1, 255, C, "CONTARA(valor1, …)", "Cuenta las celdas no vacías.", a =>
            (double)a.Values().Count(v => v is not null));
        yield return F("COUNTBLANK", "CONTAR.BLANCO", 1, 1, C, "CONTAR.BLANCO(rango)", "Cuenta las celdas vacías.", a =>
            (double)a.Range(0).Flatten().Count(v => v is null || v is string { Length: 0 }));
        yield return F("COUNTIF", "CONTAR.SI", 2, 2, C, "CONTAR.SI(rango, criterio)", "Cuenta las celdas que cumplen un criterio.", a =>
        {
            var test = Criteria.Build(a.Scalar(1));
            return (double)a.Range(0).Flatten().Count(test);
        });
        yield return F("COUNTIFS", "CONTAR.SI.CONJUNTO", 2, 255, C, "CONTAR.SI.CONJUNTO(rango1, criterio1, …)", "Cuenta con varios criterios.", a =>
        {
            var first = a.Range(0);
            return (double)Helpers.Mask(a, 0, first.Rows, first.Cols).Count(m => m);
        });
        yield return F("MAX", "MAX", 1, 255, C, "MAX(número1, …)", "Valor máximo.", a => a.Numbers().DefaultIfEmpty(0).Max());
        yield return F("MIN", "MIN", 1, 255, C, "MIN(número1, …)", "Valor mínimo.", a => a.Numbers().DefaultIfEmpty(0).Min());
        yield return F("MAXA", "MAXA", 1, 255, C, "MAXA(valor1, …)", "Máximo contando texto como 0.", a => ANumbers(a).DefaultIfEmpty(0).Max());
        yield return F("MINA", "MINA", 1, 255, C, "MINA(valor1, …)", "Mínimo contando texto como 0.", a => ANumbers(a).DefaultIfEmpty(0).Min());
        yield return F("MAXIFS", "MAX.SI.CONJUNTO", 3, 255, C, "MAX.SI.CONJUNTO(rango_max, rango_criterios1, criterio1, …)", "Máximo con criterios.", a =>
        {
            var values = a.Range(0);
            return Helpers.MaskedNumbers(values, Helpers.Mask(a, 1, values.Rows, values.Cols)).DefaultIfEmpty(0).Max();
        });
        yield return F("MINIFS", "MIN.SI.CONJUNTO", 3, 255, C, "MIN.SI.CONJUNTO(rango_min, rango_criterios1, criterio1, …)", "Mínimo con criterios.", a =>
        {
            var values = a.Range(0);
            return Helpers.MaskedNumbers(values, Helpers.Mask(a, 1, values.Rows, values.Cols)).DefaultIfEmpty(0).Min();
        });
        yield return F("MEDIAN", "MEDIANA", 1, 255, C, "MEDIANA(número1, …)", "Valor central.", a =>
        {
            var n = a.Numbers().OrderBy(x => x).ToList();
            if (n.Count == 0) return CalcError.Num;
            return n.Count % 2 == 1 ? n[n.Count / 2] : (n[n.Count / 2 - 1] + n[n.Count / 2]) / 2;
        });
        yield return F("MODE", "MODA", 1, 255, C, "MODA(número1, …)", "Valor más frecuente.", Mode);
        yield return F("MODE.SNGL", "MODA.UNO", 1, 255, C, "MODA.UNO(número1, …)", "Valor más frecuente.", Mode);
        yield return F("STDEV", "DESVEST", 1, 255, C, "DESVEST(número1, …)", "Desviación estándar de una muestra.", a => Math.Sqrt(Helpers.Variance(a.Numbers().ToList(), true)));
        yield return F("STDEV.S", "DESVEST.M", 1, 255, C, "DESVEST.M(número1, …)", "Desviación estándar de una muestra.", a => Math.Sqrt(Helpers.Variance(a.Numbers().ToList(), true)));
        yield return F("STDEVP", "DESVESTP", 1, 255, C, "DESVESTP(número1, …)", "Desviación estándar de la población.", a => Math.Sqrt(Helpers.Variance(a.Numbers().ToList(), false)));
        yield return F("STDEV.P", "DESVEST.P", 1, 255, C, "DESVEST.P(número1, …)", "Desviación estándar de la población.", a => Math.Sqrt(Helpers.Variance(a.Numbers().ToList(), false)));
        yield return F("VAR", "VAR", 1, 255, C, "VAR(número1, …)", "Varianza de una muestra.", a => Helpers.Variance(a.Numbers().ToList(), true));
        yield return F("VAR.S", "VAR.S", 1, 255, C, "VAR.S(número1, …)", "Varianza de una muestra.", a => Helpers.Variance(a.Numbers().ToList(), true));
        yield return F("VARP", "VARP", 1, 255, C, "VARP(número1, …)", "Varianza de la población.", a => Helpers.Variance(a.Numbers().ToList(), false));
        yield return F("VAR.P", "VAR.P", 1, 255, C, "VAR.P(número1, …)", "Varianza de la población.", a => Helpers.Variance(a.Numbers().ToList(), false));
        yield return F("LARGE", "K.ESIMO.MAYOR", 2, 2, C, "K.ESIMO.MAYOR(matriz, k)", "El k-ésimo valor más grande.", a =>
        {
            var n = a.Numbers(0, 1).OrderByDescending(x => x).ToList();
            var k = a.Int(1);
            return k < 1 || k > n.Count ? CalcError.Num : n[k - 1];
        });
        yield return F("SMALL", "K.ESIMO.MENOR", 2, 2, C, "K.ESIMO.MENOR(matriz, k)", "El k-ésimo valor más pequeño.", a =>
        {
            var n = a.Numbers(0, 1).OrderBy(x => x).ToList();
            var k = a.Int(1);
            return k < 1 || k > n.Count ? CalcError.Num : n[k - 1];
        });
        yield return F("RANK", "JERARQUIA", 2, 3, C, "JERARQUIA(número, referencia, [orden])", "Posición de un número en una lista.", Rank);
        yield return F("RANK.EQ", "JERARQUIA.EQV", 2, 3, C, "JERARQUIA.EQV(número, referencia, [orden])", "Posición de un número en una lista.", Rank);
        yield return F("PERCENTILE", "PERCENTIL", 2, 2, C, "PERCENTIL(matriz, k)", "Percentil k (0 a 1).", a => Helpers.Percentile(a.Numbers(0, 1).ToList(), a.Number(1)));
        yield return F("PERCENTILE.INC", "PERCENTIL.INC", 2, 2, C, "PERCENTIL.INC(matriz, k)", "Percentil k (0 a 1).", a => Helpers.Percentile(a.Numbers(0, 1).ToList(), a.Number(1)));
        yield return F("QUARTILE", "CUARTIL", 2, 2, C, "CUARTIL(matriz, cuartil)", "Cuartil (0 a 4).", a => Helpers.Percentile(a.Numbers(0, 1).ToList(), a.Int(1) / 4.0));
        yield return F("QUARTILE.INC", "CUARTIL.INC", 2, 2, C, "CUARTIL.INC(matriz, cuartil)", "Cuartil (0 a 4).", a => Helpers.Percentile(a.Numbers(0, 1).ToList(), a.Int(1) / 4.0));
        yield return F("CORREL", "COEF.DE.CORREL", 2, 2, C, "COEF.DE.CORREL(matriz1, matriz2)", "Coeficiente de correlación.", a =>
        {
            var (x, y) = Pairs(a);
            var mx = x.Average();
            var my = y.Average();
            var cov = x.Zip(y).Sum(p => (p.First - mx) * (p.Second - my));
            var sx = Math.Sqrt(x.Sum(v => (v - mx) * (v - mx)));
            var sy = Math.Sqrt(y.Sum(v => (v - my) * (v - my)));
            return sx == 0 || sy == 0 ? CalcError.Div0 : cov / (sx * sy);
        });
        yield return F("AVEDEV", "DESVPROM", 1, 255, C, "DESVPROM(número1, …)", "Desviación absoluta promedio.", a =>
        {
            var n = a.Numbers().ToList();
            if (n.Count == 0) return CalcError.Num;
            var m = n.Average();
            return n.Average(x => Math.Abs(x - m));
        });
        yield return F("GEOMEAN", "MEDIA.GEOM", 1, 255, C, "MEDIA.GEOM(número1, …)", "Media geométrica.", a =>
        {
            var n = a.Numbers().ToList();
            return n.Count == 0 || n.Any(x => x <= 0) ? CalcError.Num : Math.Exp(n.Average(Math.Log));
        });
        yield return F("SLOPE", "PENDIENTE", 2, 2, C, "PENDIENTE(conocido_y, conocido_x)", "Pendiente de la recta de regresión.", a =>
        {
            var (y, x) = Pairs(a);
            return Slope(x, y);
        });
        yield return F("INTERCEPT", "INTERSECCION.EJE", 2, 2, C, "INTERSECCION.EJE(conocido_y, conocido_x)", "Punto de corte con el eje Y.", a =>
        {
            var (y, x) = Pairs(a);
            var s = Slope(x, y);
            return s is double d ? y.Average() - d * x.Average() : s;
        });
        yield return F("FORECAST", "PRONOSTICO", 3, 3, C, "PRONOSTICO(x, conocido_y, conocido_x)", "Valor futuro por regresión lineal.", a =>
        {
            var target = a.Number(0);
            var ys = a.Range(1).Flatten().ToList();
            var xs = a.Range(2).Flatten().ToList();
            if (ys.Count != xs.Count) return CalcError.NA;
            var pairs = ys.Zip(xs).Where(p => p.First is double && p.Second is double).ToList();
            var y = pairs.Select(p => (double)p.First!).ToList();
            var x = pairs.Select(p => (double)p.Second!).ToList();
            var s = Slope(x, y);
            return s is double d ? y.Average() - d * x.Average() + d * target : s;
        });
    }

    private static IEnumerable<double> ANumbers(Args a) =>
        a.Values().Where(v => v is not null).Select(v => v switch { double d => d, bool b => b ? 1d : 0d, CalcError e => throw Helpers.Err(e), _ => 0d });

    private static object? Mode(Args a)
    {
        var groups = a.Numbers().GroupBy(x => x).Where(g => g.Count() > 1).OrderByDescending(g => g.Count()).ToList();
        return groups.Count == 0 ? CalcError.NA : groups[0].Key;
    }

    private static object? Rank(Args a)
    {
        var n = a.Number(0);
        var list = a.Numbers(1, 2).ToList();
        if (!list.Contains(n)) return CalcError.NA;
        var ascending = a.Int(2, 0) != 0;
        return (double)(list.Count(x => ascending ? x < n : x > n) + 1);
    }

    private static (List<double> A, List<double> B) Pairs(Args a)
    {
        var x = a.Range(0).Flatten().ToList();
        var y = a.Range(1).Flatten().ToList();
        if (x.Count != y.Count) throw Helpers.Err(CalcError.NA);
        var pairs = x.Zip(y).Where(p => p.First is double && p.Second is double).ToList();
        if (pairs.Count < 2) throw Helpers.Err(CalcError.Div0);
        return (pairs.Select(p => (double)p.First!).ToList(), pairs.Select(p => (double)p.Second!).ToList());
    }

    private static object Slope(List<double> x, List<double> y)
    {
        var mx = x.Average();
        var my = y.Average();
        var den = x.Sum(v => (v - mx) * (v - mx));
        return den == 0 ? CalcError.Div0 : x.Zip(y).Sum(p => (p.First - mx) * (p.Second - my)) / den;
    }
}

internal static class LogicalFunctions
{
    public static IEnumerable<FunctionDef> Defs()
    {
        const string C = "Lógicas";
        yield return F("IF", "SI", 1, 3, C, "SI(prueba_lógica, [valor_si_verdadero], [valor_si_falso])", "Devuelve un valor si la condición se cumple y otro si no.", a =>
        {
            var condition = a.Bool(0);
            if (condition) return a.IsMissing(1) ? (a.Count > 1 ? 0d : true) : a.Raw(1);
            return a.Count < 3 ? false : a.IsMissing(2) ? 0d : a.Raw(2);
        });
        yield return F("AND", "Y", 1, 255, C, "Y(lógico1, [lógico2], …)", "VERDADERO si todos los argumentos lo son.", a => Logicals(a).All(x => x));
        yield return F("OR", "O", 1, 255, C, "O(lógico1, [lógico2], …)", "VERDADERO si algún argumento lo es.", a => Logicals(a).Any(x => x));
        yield return F("XOR", "XO", 1, 255, C, "XO(lógico1, …)", "VERDADERO si un número impar de argumentos lo es.", a => Logicals(a).Count(x => x) % 2 == 1);
        yield return F("NOT", "NO", 1, 1, C, "NO(lógico)", "Invierte el valor lógico.", a => !a.Bool(0));
        yield return F("TRUE", "VERDADERO", 0, 0, C, "VERDADERO()", "El valor lógico VERDADERO.", _ => true);
        yield return F("FALSE", "FALSO", 0, 0, C, "FALSO()", "El valor lógico FALSO.", _ => false);
        yield return F("IFERROR", "SI.ERROR", 2, 2, C, "SI.ERROR(valor, valor_si_error)", "Devuelve otro valor si el primero es un error.", a =>
        {
            var v = a.Raw(0);
            if (v is RangeValue r) v = Evaluator.Intersect(r, a.Context);
            return v is CalcError ? a.Raw(1) : a.Raw(0);
        });
        yield return F("IFNA", "SI.ND", 2, 2, C, "SI.ND(valor, valor_si_nd)", "Devuelve otro valor si el primero es #N/D.", a =>
        {
            var v = a.Raw(0);
            if (v is RangeValue r) v = Evaluator.Intersect(r, a.Context);
            return v is CalcError { Type: ErrorType.NA } ? a.Raw(1) : a.Raw(0);
        });
        yield return F("IFS", "SI.CONJUNTO", 2, 254, C, "SI.CONJUNTO(prueba1, valor1, [prueba2, valor2], …)", "Primera condición que se cumple.", a =>
        {
            for (var i = 0; i + 1 < a.Count; i += 2)
                if (a.Bool(i)) return a.Raw(i + 1);
            return CalcError.NA;
        });
        yield return F("SWITCH", "CAMBIAR", 3, 254, C, "CAMBIAR(expresión, valor1, resultado1, …, [predeterminado])", "Elige un resultado según el valor.", a =>
        {
            var value = a.Scalar(0);
            var i = 1;
            for (; i + 1 < a.Count; i += 2)
                if (V.AreEqual(value, a.Scalar(i))) return a.Raw(i + 1);
            return i < a.Count ? a.Raw(i) : CalcError.NA;
        });
    }

    private static IEnumerable<bool> Logicals(Args a)
    {
        var any = false;
        foreach (var v in a.Values())
        {
            switch (v)
            {
                case CalcError e: throw Helpers.Err(e);
                case bool b: any = true; yield return b; break;
                case double d: any = true; yield return d != 0; break;
                case string s when s.Length > 0 && V.ToBool(s) is bool sb: any = true; yield return sb; break;
            }
        }
        if (!any) throw Helpers.Err(CalcError.Value);
    }
}
