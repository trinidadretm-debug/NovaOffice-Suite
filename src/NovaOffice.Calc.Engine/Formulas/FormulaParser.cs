using System.Globalization;
using System.Text;

namespace NovaOffice.Calc.Engine.Formulas;

// ─────────────────────────────── Árbol sintáctico ───────────────────────────────

public abstract record Node;
public sealed record NumberNode(double Value) : Node;
public sealed record TextNode(string Value) : Node;
public sealed record BoolNode(bool Value) : Node;
public sealed record ErrorNode(CalcError Error) : Node;

/// <summary>Referencia a celda. Sheet = null significa "la hoja de la fórmula".</summary>
public sealed record RefNode(string? Sheet, int Row, int Col, bool AbsRow, bool AbsCol) : Node
{
    public CellRef Cell => new(Row, Col);
}

/// <summary>Rango A1:B5 (o columnas completas A:C si WholeColumns).</summary>
public sealed record RangeNode(string? Sheet, int Row1, int Col1, int Row2, int Col2,
    bool AbsRow1, bool AbsCol1, bool AbsRow2, bool AbsCol2, bool WholeColumns = false) : Node
{
    public RangeRef Range => new(Row1, Col1, Row2, Col2);
}

/// <summary>Nombre definido del libro (por ejemplo «ITBIS» o «Precios»).</summary>
public sealed record NameNode(string Name) : Node;

/// <summary>
/// Fórmula de un archivo que NovaCalc no sabe calcular: se muestra su último valor y se guarda el texto
/// original, para que Excel la siga calculando.
/// </summary>
public sealed record RawNode(string Text, object? Cached) : Node;

public sealed record UnaryNode(char Op, Node Operand) : Node;
public sealed record BinaryNode(string Op, Node Left, Node Right) : Node;

/// <summary>Llamada a función. Name es el nombre canónico en inglés (como se guarda en .xlsx).</summary>
public sealed record FuncNode(string Name, IReadOnlyList<Node> Args) : Node;

public sealed class FormulaException(string message) : Exception(message);

// ─────────────────────────────── Analizador ───────────────────────────────

/// <summary>
/// Analizador de fórmulas. Acepta nombres de función en español (SUMA, BUSCARV, CONTAR.SI) o en inglés
/// (SUM, VLOOKUP), separadores "," o ";", referencias relativas/absolutas, rangos, columnas completas y
/// referencias a otras hojas ('Hoja 2'!A1).
/// </summary>
public sealed class FormulaParser
{
    private enum T { Number, Text, Ident, Quoted, Error, Op, LParen, RParen, Sep, Colon, Bang, End }

    private readonly record struct Token(T Kind, string Text);

    private readonly List<Token> _tokens;
    private int _pos;

    // Los mismos límites que Excel: evitan que una fórmula absurda (o maliciosa) agote la pila.
    private const int MaxLength = 8192;
    private const int MaxDepth = 128;
    private int _depth;

    private FormulaParser(string text)
    {
        if (text.Length > MaxLength) throw new FormulaException($"La fórmula es demasiado larga (máximo {MaxLength} caracteres).");
        _tokens = Lex(text);
    }

    private void Enter()
    {
        if (++_depth > MaxDepth) throw new FormulaException("La fórmula tiene demasiados niveles anidados.");
    }

    public static Node Parse(string formula)
    {
        var text = formula.TrimStart();
        if (text.StartsWith('=')) text = text[1..];
        var parser = new FormulaParser(text);
        var node = parser.ParseComparison();
        if (parser.Peek.Kind != T.End) throw new FormulaException($"Sobra «{parser.Peek.Text}» en la fórmula.");
        return node;
    }

    public static bool TryParse(string formula, out Node? node, out string? error)
    {
        try
        {
            node = Parse(formula);
            error = null;
            return true;
        }
        catch (FormulaException ex)
        {
            node = null;
            error = ex.Message;
            return false;
        }
    }

    private Token Peek => _tokens[_pos];
    private Token Next() => _tokens[_pos++];

    private bool Accept(T kind, string? text = null)
    {
        if (Peek.Kind != kind || (text is not null && Peek.Text != text)) return false;
        _pos++;
        return true;
    }

    private static List<Token> Lex(string s)
    {
        var tokens = new List<Token>();
        var i = 0;
        while (i < s.Length)
        {
            var c = s[i];
            if (char.IsWhiteSpace(c)) { i++; continue; }
            if (char.IsDigit(c) || (c == '.' && i + 1 < s.Length && char.IsDigit(s[i + 1])))
            {
                var start = i;
                while (i < s.Length && (char.IsDigit(s[i]) || s[i] == '.')) i++;
                if (i < s.Length && (s[i] is 'e' or 'E') && i + 1 < s.Length && (char.IsDigit(s[i + 1]) || s[i + 1] is '+' or '-'))
                {
                    i += 2;
                    while (i < s.Length && char.IsDigit(s[i])) i++;
                }
                // "1:3" (filas completas) o identificadores que empiezan con cifra no se admiten: número.
                tokens.Add(new Token(T.Number, s[start..i]));
                continue;
            }
            switch (c)
            {
                case '"':
                {
                    var sb = new StringBuilder();
                    i++;
                    while (true)
                    {
                        if (i >= s.Length) throw new FormulaException("Falta cerrar las comillas.");
                        if (s[i] == '"')
                        {
                            if (i + 1 < s.Length && s[i + 1] == '"') { sb.Append('"'); i += 2; continue; }
                            i++;
                            break;
                        }
                        sb.Append(s[i++]);
                    }
                    tokens.Add(new Token(T.Text, sb.ToString()));
                    continue;
                }
                case '\'':
                {
                    var sb = new StringBuilder();
                    i++;
                    while (true)
                    {
                        if (i >= s.Length) throw new FormulaException("Falta cerrar la comilla del nombre de hoja.");
                        if (s[i] == '\'')
                        {
                            if (i + 1 < s.Length && s[i + 1] == '\'') { sb.Append('\''); i += 2; continue; }
                            i++;
                            break;
                        }
                        sb.Append(s[i++]);
                    }
                    tokens.Add(new Token(T.Quoted, sb.ToString()));
                    continue;
                }
                case '#':
                {
                    var start = i;
                    i++;
                    while (i < s.Length && (char.IsLetterOrDigit(s[i]) || s[i] is '/' or '!' or '?' or '¡' or '¿')) i++;
                    tokens.Add(new Token(T.Error, s[start..i]));
                    continue;
                }
                case '(': tokens.Add(new Token(T.LParen, "(")); i++; continue;
                case ')': tokens.Add(new Token(T.RParen, ")")); i++; continue;
                case ',' or ';': tokens.Add(new Token(T.Sep, ",")); i++; continue;
                case ':': tokens.Add(new Token(T.Colon, ":")); i++; continue;
                case '!': tokens.Add(new Token(T.Bang, "!")); i++; continue;
                case '<' when i + 1 < s.Length && s[i + 1] is '=' or '>':
                case '>' when i + 1 < s.Length && s[i + 1] == '=':
                    tokens.Add(new Token(T.Op, s.Substring(i, 2))); i += 2; continue;
                case '+' or '-' or '*' or '/' or '^' or '&' or '=' or '<' or '>' or '%':
                    tokens.Add(new Token(T.Op, c.ToString())); i++; continue;
            }
            if (char.IsLetter(c) || c is '_' or '$' or '\\')
            {
                var start = i;
                while (i < s.Length && (char.IsLetterOrDigit(s[i]) || s[i] is '_' or '.' or '$' or '\\')) i++;
                tokens.Add(new Token(T.Ident, s[start..i]));
                continue;
            }
            throw new FormulaException($"Carácter no válido «{c}».");
        }
        tokens.Add(new Token(T.End, ""));
        return tokens;
    }

    private Node ParseComparison()
    {
        var left = ParseConcat();
        while (Peek.Kind == T.Op && Peek.Text is "=" or "<>" or "<" or ">" or "<=" or ">=")
        {
            var op = Next().Text;
            left = new BinaryNode(op, left, ParseConcat());
        }
        return left;
    }

    private Node ParseConcat()
    {
        var left = ParseAdditive();
        while (Accept(T.Op, "&")) left = new BinaryNode("&", left, ParseAdditive());
        return left;
    }

    private Node ParseAdditive()
    {
        var left = ParseMultiplicative();
        while (Peek.Kind == T.Op && Peek.Text is "+" or "-")
        {
            var op = Next().Text;
            left = new BinaryNode(op, left, ParseMultiplicative());
        }
        return left;
    }

    private Node ParseMultiplicative()
    {
        var left = ParsePower();
        while (Peek.Kind == T.Op && Peek.Text is "*" or "/")
        {
            var op = Next().Text;
            left = new BinaryNode(op, left, ParsePower());
        }
        return left;
    }

    private Node ParsePower()
    {
        var left = ParseUnary();
        while (Accept(T.Op, "^")) left = new BinaryNode("^", left, ParseUnary());
        return left;
    }

    // Como en Excel, el signo negativo se aplica antes que la potencia: -2^2 = 4.
    private Node ParseUnary()
    {
        if (Peek.Kind == T.Op && Peek.Text is "-" or "+")
        {
            var op = Next().Text[0];
            Enter();
            var operand = ParseUnary();
            _depth--;
            return new UnaryNode(op, operand);
        }
        var node = ParsePrimary();
        while (Accept(T.Op, "%")) node = new UnaryNode('%', node);
        return node;
    }

    private Node ParsePrimary()
    {
        var t = Next();
        switch (t.Kind)
        {
            case T.Number:
                return double.TryParse(t.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out var d)
                    ? new NumberNode(d) : throw new FormulaException($"Número no válido «{t.Text}».");
            case T.Text:
                return new TextNode(t.Text);
            case T.Error:
                return new ErrorNode(CalcError.FromCode(t.Text) ?? throw new FormulaException($"Error desconocido «{t.Text}»."));
            case T.LParen:
                Enter();
                var inner = ParseComparison();
                _depth--;
                if (!Accept(T.RParen)) throw new FormulaException("Falta cerrar un paréntesis.");
                return inner;
            case T.Quoted:
                if (!Accept(T.Bang)) throw new FormulaException("Después del nombre de hoja debe ir «!».");
                return ParseReference(t.Text);
            case T.Ident:
                if (Peek.Kind == T.LParen) return ParseFunction(t.Text);
                if (Peek.Kind == T.Bang)
                {
                    Next();
                    return ParseReference(t.Text);
                }
                var upper = t.Text.ToUpperInvariant();
                if (upper is "TRUE" or "VERDADERO") return new BoolNode(true);
                if (upper is "FALSE" or "FALSO") return new BoolNode(false);
                _pos--;
                return ParseReference(null);
            default:
                throw new FormulaException(t.Kind == T.End ? "La fórmula está incompleta." : $"No se esperaba «{t.Text}».");
        }
    }

    private Node ParseFunction(string name)
    {
        Next(); // (
        Enter();
        var args = new List<Node>();
        if (!Accept(T.RParen))
        {
            while (true)
            {
                // Argumento omitido: SI(A1;;3)
                if (Peek.Kind is T.Sep or T.RParen) args.Add(new TextNode("\u0000omitido"));
                else args.Add(ParseComparison());
                if (Accept(T.RParen)) break;
                if (!Accept(T.Sep)) throw new FormulaException($"Falta «,» o «)» en {name}.");
            }
        }
        _depth--;
        var canonical = Functions.FunctionRegistry.Canonical(name);
        return new FuncNode(canonical, args);
    }

    private Node ParseReference(string? sheet)
    {
        var t = Next();
        if (t.Kind != T.Ident) throw new FormulaException(t.Kind == T.End ? "La fórmula está incompleta." : $"No se esperaba «{t.Text}».");
        var first = t.Text;

        if (Accept(T.Colon))
        {
            var second = Next();
            if (second.Kind is not (T.Ident or T.Number)) throw new FormulaException("Rango incompleto.");
            if (TryParseRef(first, out var a) && TryParseRef(second.Text, out var b))
                return new RangeNode(sheet, a.Row, a.Col, b.Row, b.Col, a.AbsRow, a.AbsCol, b.AbsRow, b.AbsCol);
            if (TryParseColumn(first, out var c1, out var abs1) && TryParseColumn(second.Text, out var c2, out var abs2))
                return new RangeNode(sheet, 0, c1, CellRef.MaxRows - 1, c2, true, abs1, true, abs2, WholeColumns: true);
            throw new FormulaException($"Rango no válido «{first}:{second.Text}».");
        }

        if (TryParseRef(first, out var r)) return new RefNode(sheet, r.Row, r.Col, r.AbsRow, r.AbsCol);
        if (sheet is null && IsValidName(first)) return new NameNode(first);
        throw new FormulaException($"Nombre desconocido «{first}».");
    }

    /// <summary>Nombre definido admisible: empieza por letra o «_», sin espacios y que no parezca una celda.</summary>
    public static bool IsValidName(string name) =>
        name.Length is > 0 and <= 255 && (char.IsLetter(name[0]) || name[0] is '_' or '\\') &&
        name.All(c => char.IsLetterOrDigit(c) || c is '_' or '.' or '\\') && !TryParseRef(name, out _) &&
        name.ToUpperInvariant() is not ("R" or "C" or "TRUE" or "FALSE" or "VERDADERO" or "FALSO");

    private readonly record struct ParsedRef(int Row, int Col, bool AbsRow, bool AbsCol);

    private static bool TryParseRef(string text, out ParsedRef r)
    {
        r = default;
        var i = 0;
        var absCol = i < text.Length && text[i] == '$';
        if (absCol) i++;
        var colStart = i;
        while (i < text.Length && char.IsAsciiLetter(text[i])) i++;
        if (i == colStart || i - colStart > 3) return false;
        var col = CellRef.ColumnIndex(text[colStart..i]);
        var absRow = i < text.Length && text[i] == '$';
        if (absRow) i++;
        var rowStart = i;
        while (i < text.Length && char.IsAsciiDigit(text[i])) i++;
        if (i == rowStart || i != text.Length) return false;
        if (!int.TryParse(text[rowStart..], out var row) || row < 1 || row > CellRef.MaxRows || col >= CellRef.MaxCols) return false;
        r = new ParsedRef(row - 1, col, absRow, absCol);
        return true;
    }

    private static bool TryParseColumn(string text, out int col, out bool abs)
    {
        abs = text.StartsWith('$');
        var letters = abs ? text[1..] : text;
        col = letters.Length is >= 1 and <= 3 && letters.All(char.IsAsciiLetter) ? CellRef.ColumnIndex(letters) : -1;
        return col >= 0;
    }
}

// ─────────────────────────────── Impresión ───────────────────────────────

/// <summary>Convierte un árbol en texto, con nombres en español (para editar) o en inglés (para guardar).</summary>
public static class FormulaPrinter
{
    public static string Print(Node node, bool spanish) => Print(node, spanish, 0);

    /// <summary>Texto para guardar en .xlsx: nombres en inglés y prefijo _xlfn. en funciones modernas.</summary>
    public static string PrintForFile(Node node) => Print(node, false, 0, xlfn: true);

    private static int Precedence(string op) => op switch
    {
        "=" or "<>" or "<" or ">" or "<=" or ">=" => 1,
        "&" => 2,
        "+" or "-" => 3,
        "*" or "/" => 4,
        "^" => 5,
        _ => 6,
    };

    private static string Print(Node node, bool spanish, int parentPrecedence, bool xlfn = false)
    {
        switch (node)
        {
            case NumberNode n: return n.Value.ToString("R", CultureInfo.InvariantCulture);
            case TextNode t when t.Value == "\u0000omitido": return "";
            case TextNode t: return "\"" + t.Value.Replace("\"", "\"\"") + "\"";
            case BoolNode b: return spanish ? (b.Value ? "VERDADERO" : "FALSO") : (b.Value ? "TRUE" : "FALSE");
            case ErrorNode e: return spanish ? e.Error.Display : e.Error.Code;
            case RefNode r: return SheetPrefix(r.Sheet) + RefText(r.Row, r.Col, r.AbsRow, r.AbsCol);
            case RangeNode g when g.WholeColumns:
                return SheetPrefix(g.Sheet) + (g.AbsCol1 ? "$" : "") + CellRef.ColumnName(g.Col1) + ":" + (g.AbsCol2 ? "$" : "") + CellRef.ColumnName(g.Col2);
            case RangeNode g:
                return SheetPrefix(g.Sheet) + RefText(g.Row1, g.Col1, g.AbsRow1, g.AbsCol1) + ":" + RefText(g.Row2, g.Col2, g.AbsRow2, g.AbsCol2);
            case NameNode n: return n.Name;
            case RawNode raw: return raw.Text;
            case UnaryNode u when u.Op == '%': return Print(u.Operand, spanish, 6, xlfn) + "%";
            case UnaryNode u: return u.Op + Print(u.Operand, spanish, 6, xlfn);
            case BinaryNode b:
            {
                var p = Precedence(b.Op);
                var text = Print(b.Left, spanish, p, xlfn) + b.Op + Print(b.Right, spanish, p + 1, xlfn);
                return p < parentPrecedence ? "(" + text + ")" : text;
            }
            case FuncNode f:
            {
                var name = spanish ? Functions.FunctionRegistry.SpanishName(f.Name) : f.Name;
                if (xlfn && Functions.FunctionRegistry.NeedsXlfnPrefix.Contains(f.Name)) name = (f.Name is "FILTER" or "SORT" ? "_xlfn._xlws." : "_xlfn.") + name;
                return name + "(" + string.Join(",", f.Args.Select(a => Print(a, spanish, 0, xlfn))) + ")";
            }
            default: return "";
        }
    }

    private static string RefText(int row, int col, bool absRow, bool absCol) =>
        (absCol ? "$" : "") + CellRef.ColumnName(col) + (absRow ? "$" : "") + (row + 1);

    public static string SheetPrefix(string? sheet)
    {
        if (sheet is null) return "";
        var simple = sheet.Length > 0 && !char.IsDigit(sheet[0]) && sheet.All(c => char.IsLetterOrDigit(c) || c == '_');
        return (simple ? sheet : "'" + sheet.Replace("'", "''") + "'") + "!";
    }
}

// ─────────────────────────────── Transformaciones ───────────────────────────────

/// <summary>Ajuste de referencias al copiar, rellenar, insertar/eliminar filas o columnas y renombrar hojas.</summary>
public static class FormulaTransform
{
    /// <summary>Desplaza las partes relativas (copiar/pegar, rellenar). Fuera de la hoja → #¡REF!</summary>
    public static Node Shift(Node node, int dRow, int dCol) => Map(node, n => n switch
    {
        RefNode r => ShiftRef(r, dRow, dCol),
        RangeNode g => ShiftRange(g, dRow, dCol),
        _ => null,
    });

    private static Node ShiftRef(RefNode r, int dRow, int dCol)
    {
        var row = r.AbsRow ? r.Row : r.Row + dRow;
        var col = r.AbsCol ? r.Col : r.Col + dCol;
        return new CellRef(row, col).IsValid ? r with { Row = row, Col = col } : new ErrorNode(CalcError.Ref);
    }

    private static Node ShiftRange(RangeNode g, int dRow, int dCol)
    {
        var r1 = g.AbsRow1 || g.WholeColumns ? g.Row1 : g.Row1 + dRow;
        var r2 = g.AbsRow2 || g.WholeColumns ? g.Row2 : g.Row2 + dRow;
        var c1 = g.AbsCol1 ? g.Col1 : g.Col1 + dCol;
        var c2 = g.AbsCol2 ? g.Col2 : g.Col2 + dCol;
        if (!new CellRef(r1, c1).IsValid || !new CellRef(r2, c2).IsValid) return new ErrorNode(CalcError.Ref);
        return g with { Row1 = r1, Row2 = r2, Col1 = c1, Col2 = c2 };
    }

    /// <summary>
    /// Ajusta referencias tras insertar (count &gt; 0) o eliminar (count &lt; 0) filas o columnas en la hoja
    /// <paramref name="target"/>. <paramref name="formulaSheet"/> es la hoja donde está la fórmula.
    /// </summary>
    public static Node AdjustStructure(Node node, string formulaSheet, string target, bool rows, int index, int count) =>
        Map(node, n =>
        {
            switch (n)
            {
                case RefNode r when Targets(r.Sheet, formulaSheet, target):
                {
                    var v = rows ? r.Row : r.Col;
                    var nv = MovePoint(v, index, count);
                    if (nv is null) return new ErrorNode(CalcError.Ref);
                    return rows ? r with { Row = nv.Value } : r with { Col = nv.Value };
                }
                case RangeNode g when Targets(g.Sheet, formulaSheet, target) && !(rows && g.WholeColumns):
                {
                    var (a, b) = rows ? (g.Row1, g.Row2) : (g.Col1, g.Col2);
                    var moved = MoveSpan(a, b, index, count);
                    if (moved is null) return new ErrorNode(CalcError.Ref);
                    return rows ? g with { Row1 = moved.Value.Start, Row2 = moved.Value.End }
                        : g with { Col1 = moved.Value.Start, Col2 = moved.Value.End };
                }
                default:
                    return null;
            }
        });

    private static bool Targets(string? refSheet, string formulaSheet, string target) =>
        string.Equals(refSheet ?? formulaSheet, target, StringComparison.OrdinalIgnoreCase);

    private static int? MovePoint(int v, int index, int count)
    {
        if (count > 0) return v >= index ? v + count : v;
        var removedEnd = index - count; // exclusivo
        if (v < index) return v;
        if (v < removedEnd) return null;
        return v + count;
    }

    private static (int Start, int End)? MoveSpan(int a, int b, int index, int count)
    {
        if (count > 0)
        {
            var na = a >= index ? a + count : a;
            var nb = b >= index ? b + count : b;
            return (na, nb);
        }
        var removedEnd = index - count;
        if (a >= index && b < removedEnd) return null; // todo el rango eliminado
        var start = a < index ? a : a < removedEnd ? index : a + count;
        var end = b < index ? b : b < removedEnd ? index - 1 : b + count;
        return end < start ? null : (start, end);
    }

    public static Node RenameSheet(Node node, string oldName, string newName) => Map(node, n => n switch
    {
        RefNode r when string.Equals(r.Sheet, oldName, StringComparison.OrdinalIgnoreCase) => r with { Sheet = newName },
        RangeNode g when string.Equals(g.Sheet, oldName, StringComparison.OrdinalIgnoreCase) => g with { Sheet = newName },
        _ => null,
    });

    /// <summary>Referencias a una hoja que se elimina pasan a #¡REF!</summary>
    public static Node RemoveSheet(Node node, string name) => Map(node, n => n switch
    {
        RefNode r when string.Equals(r.Sheet, name, StringComparison.OrdinalIgnoreCase) => new ErrorNode(CalcError.Ref),
        RangeNode g when string.Equals(g.Sheet, name, StringComparison.OrdinalIgnoreCase) => new ErrorNode(CalcError.Ref),
        _ => null,
    });

    /// <summary>
    /// Mover celdas (cortar y pegar): las referencias al bloque <paramref name="source"/> pasan a apuntar a su nuevo
    /// sitio. <paramref name="origin"/> es la hoja donde estaba la fórmula y <paramref name="host"/> la hoja donde queda.
    /// </summary>
    public static Node MoveRefs(Node node, string origin, string host, string sourceSheet, RangeRef source, string targetSheet, int dRow, int dCol)
    {
        (string? Sheet, bool Moved) Where(string? sheet, RangeRef range)
        {
            var moved = Targets(sheet, origin, sourceSheet) && source.Contains(range.TopLeft) && source.Contains(new CellRef(range.Row2, range.Col2));
            var at = moved ? targetSheet : sheet ?? origin;
            var same = string.Equals(at, host, StringComparison.OrdinalIgnoreCase);
            return (same && (sheet is null || moved) ? null : at, moved);
        }
        return Map(node, n =>
        {
            switch (n)
            {
                case RefNode r:
                {
                    var (sheet, moved) = Where(r.Sheet, RangeRef.Single(r.Cell));
                    return moved ? r with { Sheet = sheet, Row = r.Row + dRow, Col = r.Col + dCol } : r with { Sheet = sheet };
                }
                case RangeNode g:
                {
                    var (sheet, moved) = Where(g.Sheet, g.Range);
                    return moved && !g.WholeColumns
                        ? g with { Sheet = sheet, Row1 = g.Row1 + dRow, Row2 = g.Row2 + dRow, Col1 = g.Col1 + dCol, Col2 = g.Col2 + dCol }
                        : g with { Sheet = sheet };
                }
                default: return null;
            }
        });
    }

    /// <summary>Recorre el árbol; <paramref name="replace"/> devuelve un nodo nuevo o null para seguir recorriendo.</summary>
    public static Node Map(Node node, Func<Node, Node?> replace)
    {
        var replaced = replace(node);
        if (replaced is not null) return replaced;
        return node switch
        {
            UnaryNode u => u with { Operand = Map(u.Operand, replace) },
            BinaryNode b => b with { Left = Map(b.Left, replace), Right = Map(b.Right, replace) },
            FuncNode f => f with { Args = f.Args.Select(a => Map(a, replace)).ToList() },
            _ => node,
        };
    }

    public static IEnumerable<Node> Descendants(Node node)
    {
        var pending = new Stack<Node>();
        pending.Push(node);
        while (pending.TryPop(out var current))
        {
            yield return current;
            switch (current)
            {
                case UnaryNode u:
                    pending.Push(u.Operand);
                    break;
                case BinaryNode b:
                    pending.Push(b.Right);
                    pending.Push(b.Left);
                    break;
                case FuncNode f:
                    for (var i = f.Args.Count - 1; i >= 0; i--) pending.Push(f.Args[i]);
                    break;
            }
        }
    }
}
