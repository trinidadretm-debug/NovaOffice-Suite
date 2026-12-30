using NovaOffice.Calc.Engine.Functions;

namespace NovaOffice.Calc.Engine.Formulas;

/// <summary>Argumento omitido en una llamada (SI(A1;;3)).</summary>
public sealed class Missing
{
    public static readonly Missing Value = new();
    private Missing() { }
}

/// <summary>Evalúa el árbol de una fórmula. Los rangos se operan elemento a elemento (fórmulas matriciales).</summary>
public static class Evaluator
{
    public static object? Evaluate(Node node, EvalContext ctx)
    {
        // Cadenas de miles de fórmulas dependientes: un desbordamiento de pila cerraría la aplicación
        // (no se puede capturar), así que antes de agotarla se sigue en un hilo con una pila mayor.
        if (!System.Runtime.CompilerServices.RuntimeHelpers.TryEnsureSufficientExecutionStack())
            return DeepStack.Run(() => Evaluate(node, ctx));
        switch (node)
        {
            case NumberNode n: return n.Value;
            case TextNode t when t.Value == "\u0000omitido": return Missing.Value;
            case TextNode t: return t.Value;
            case BoolNode b: return b.Value;
            case ErrorNode e: return e.Error;
            case RefNode r: return ctx.Engine.ValueOf(ctx.SheetFor(r.Sheet), r.Cell);
            case RangeNode g: return ctx.ReadRange(ctx.SheetFor(g.Sheet), g.Range, g.WholeColumns);
            case NameNode n: return ctx.EvaluateName(n.Name);
            case RawNode raw: return raw.Cached;
            case UnaryNode u: return Unary(u.Op, Evaluate(u.Operand, ctx));
            case BinaryNode b: return Binary(b.Op, Evaluate(b.Left, ctx), Evaluate(b.Right, ctx));
            case FuncNode f: return Call(f, ctx);
            default: return CalcError.Value;
        }
    }

    private static object? Call(FuncNode f, EvalContext ctx)
    {
        var def = FunctionRegistry.Find(f.Name);
        if (def is null) return CalcError.Name;
        if (f.Args.Count < def.MinArgs || f.Args.Count > def.MaxArgs) return CalcError.Value;
        try
        {
            return def.Impl(new Args(ctx, f.Args));
        }
        catch (CalcErrorException ex)
        {
            return ex.Error;
        }
        catch (ArgumentOutOfRangeException)
        {
            return CalcError.Num;
        }
        catch (OverflowException)
        {
            return CalcError.Num;
        }
    }

    /// <summary>Resultado que se guarda en la celda: un rango se reduce a un valor (intersección implícita).</summary>
    public static object? Finalize(object? value, EvalContext ctx) => value switch
    {
        null => 0d,
        Missing => 0d,
        RangeValue r => Finalize(Intersect(r, ctx) ?? 0d, ctx),
        double d => V.Number(d),
        _ => value,
    };

    /// <summary>Intersección implícita: si el rango es una columna, se toma la fila de la fórmula (y viceversa).</summary>
    public static object? Intersect(RangeValue r, EvalContext ctx)
    {
        if (r.Rows == 0 || r.Cols == 0) return CalcError.Value;
        if (r.Rows == 1 && r.Cols == 1) return r[0, 0];
        if (r.Source is { } src && r.Sheet == ctx.Sheet)
        {
            if (r.Cols == 1 && ctx.Cell.Row >= src.Row1 && ctx.Cell.Row <= src.Row2) return r[ctx.Cell.Row - src.Row1, 0];
            if (r.Rows == 1 && ctx.Cell.Col >= src.Col1 && ctx.Cell.Col <= src.Col2) return r[0, ctx.Cell.Col - src.Col1];
        }
        return r[0, 0];
    }

    private static object? Unary(char op, object? v)
    {
        if (v is RangeValue r) return Map(r, x => Unary(op, x));
        if (v is Missing) v = null;
        var n = V.ToNumber(v);
        if (n is CalcError) return n;
        var d = (double)n;
        return op switch { '-' => -d, '%' => d / 100, _ => d };
    }

    public static object? Binary(string op, object? a, object? b)
    {
        if (a is Missing) a = null;
        if (b is Missing) b = null;
        if (a is RangeValue || b is RangeValue) return Elementwise(op, a, b);

        switch (op)
        {
            case "&":
                if (a is CalcError ea) return ea;
                if (b is CalcError eb) return eb;
                return V.ToText(a) + V.ToText(b);
            case "=" or "<>" or "<" or ">" or "<=" or ">=":
                if (a is CalcError ca) return ca;
                if (b is CalcError cb) return cb;
                var cmp = V.Compare(a, b);
                return op switch
                {
                    "=" => cmp == 0, "<>" => cmp != 0, "<" => cmp < 0, ">" => cmp > 0, "<=" => cmp <= 0, _ => cmp >= 0,
                };
        }

        var na = V.ToNumber(a);
        if (na is CalcError e1) return e1;
        var nb = V.ToNumber(b);
        if (nb is CalcError e2) return e2;
        var x = (double)na;
        var y = (double)nb;
        return op switch
        {
            "+" => x + y,
            "-" => x - y,
            "*" => x * y,
            "/" => y == 0 ? CalcError.Div0 : x / y,
            "^" => x == 0 && y < 0 ? CalcError.Div0 : V.Number(Math.Pow(x, y)),
            _ => CalcError.Value,
        };
    }

    private static object Elementwise(string op, object? a, object? b)
    {
        var ra = a as RangeValue;
        var rb = b as RangeValue;
        var rows = Math.Max(ra?.Rows ?? 1, rb?.Rows ?? 1);
        var cols = Math.Max(ra?.Cols ?? 1, rb?.Cols ?? 1);
        var result = new object?[rows, cols];
        for (var r = 0; r < rows; r++)
        for (var c = 0; c < cols; c++)
            result[r, c] = Binary(op, Element(ra, a, r, c), Element(rb, b, r, c));
        return new RangeValue(result);
    }

    private static object? Element(RangeValue? range, object? scalar, int r, int c)
    {
        if (range is null) return scalar;
        var rr = range.Rows == 1 ? 0 : r;
        var cc = range.Cols == 1 ? 0 : c;
        return rr < range.Rows && cc < range.Cols ? range[rr, cc] : CalcError.NA;
    }

    public static RangeValue Map(RangeValue r, Func<object?, object?> f)
    {
        var result = new object?[r.Rows, r.Cols];
        for (var i = 0; i < r.Rows; i++)
        for (var j = 0; j < r.Cols; j++)
            result[i, j] = f(r[i, j]);
        return new RangeValue(result);
    }
}
