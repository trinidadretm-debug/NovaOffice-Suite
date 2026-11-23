using System.Text;

namespace NovaOffice.Calc.Engine;

/// <summary>Referencia a una celda (base 0). A1 = (0,0).</summary>
public readonly record struct CellRef(int Row, int Col)
{
    public const int MaxRows = 1_048_576;
    public const int MaxCols = 16_384;

    public bool IsValid => Row >= 0 && Col >= 0 && Row < MaxRows && Col < MaxCols;

    public long Key => ((long)Row << 15) | (uint)Col;

    public static CellRef FromKey(long key) => new((int)(key >> 15), (int)(key & 0x7FFF));

    public CellRef Offset(int rows, int cols) => new(Row + rows, Col + cols);

    public override string ToString() => ColumnName(Col) + (Row + 1);

    public static string ColumnName(int col)
    {
        var sb = new StringBuilder();
        col++;
        while (col > 0)
        {
            var rem = (col - 1) % 26;
            sb.Insert(0, (char)('A' + rem));
            col = (col - 1) / 26;
        }
        return sb.ToString();
    }

    public static int ColumnIndex(string letters)
    {
        var col = 0;
        foreach (var c in letters.ToUpperInvariant())
        {
            if (c is < 'A' or > 'Z') return -1;
            col = col * 26 + (c - 'A' + 1);
        }
        return col - 1;
    }

    /// <summary>Interpreta "B3", "$B$3", "b3".</summary>
    public static bool TryParse(string text, out CellRef cell)
    {
        cell = default;
        var t = text.Trim().Replace("$", "");
        var i = 0;
        while (i < t.Length && char.IsLetter(t[i])) i++;
        if (i == 0 || i > 3 || i == t.Length) return false;
        if (!int.TryParse(t[i..], out var row) || row < 1) return false;
        var col = ColumnIndex(t[..i]);
        cell = new CellRef(row - 1, col);
        return cell.IsValid;
    }

    public static CellRef Parse(string text) =>
        TryParse(text, out var c) ? c : throw new FormatException($"Referencia no válida: {text}");
}

/// <summary>Rango rectangular normalizado (Row1 ≤ Row2, Col1 ≤ Col2).</summary>
public readonly record struct RangeRef
{
    public RangeRef(int row1, int col1, int row2, int col2)
    {
        Row1 = Math.Min(row1, row2);
        Row2 = Math.Max(row1, row2);
        Col1 = Math.Min(col1, col2);
        Col2 = Math.Max(col1, col2);
    }

    public RangeRef(CellRef a, CellRef b) : this(a.Row, a.Col, b.Row, b.Col) { }

    public int Row1 { get; }
    public int Col1 { get; }
    public int Row2 { get; }
    public int Col2 { get; }
    public int Rows => Row2 - Row1 + 1;
    public int Cols => Col2 - Col1 + 1;
    public long Count => (long)Rows * Cols;
    public CellRef TopLeft => new(Row1, Col1);
    public CellRef BottomRight => new(Row2, Col2);
    public bool IsSingleCell => Row1 == Row2 && Col1 == Col2;

    public static RangeRef Single(CellRef c) => new(c.Row, c.Col, c.Row, c.Col);

    public bool Contains(CellRef c) => c.Row >= Row1 && c.Row <= Row2 && c.Col >= Col1 && c.Col <= Col2;

    public bool Intersects(RangeRef o) => o.Row1 <= Row2 && o.Row2 >= Row1 && o.Col1 <= Col2 && o.Col2 >= Col1;

    public RangeRef Union(RangeRef o) => new(Math.Min(Row1, o.Row1), Math.Min(Col1, o.Col1), Math.Max(Row2, o.Row2), Math.Max(Col2, o.Col2));

    public IEnumerable<CellRef> Cells()
    {
        for (var r = Row1; r <= Row2; r++)
        for (var c = Col1; c <= Col2; c++)
            yield return new CellRef(r, c);
    }

    public override string ToString() => IsSingleCell ? TopLeft.ToString() : $"{TopLeft}:{BottomRight}";

    public static bool TryParse(string text, out RangeRef range)
    {
        range = default;
        var parts = text.Split(':');
        if (parts.Length == 1 && CellRef.TryParse(parts[0], out var single))
        {
            range = Single(single);
            return true;
        }
        if (parts.Length == 2 && CellRef.TryParse(parts[0], out var a) && CellRef.TryParse(parts[1], out var b))
        {
            range = new RangeRef(a, b);
            return true;
        }
        return false;
    }

    public static RangeRef Parse(string text) =>
        TryParse(text, out var r) ? r : throw new FormatException($"Rango no válido: {text}");
}
