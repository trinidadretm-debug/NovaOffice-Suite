using System.Windows.Documents;

namespace NovaOffice.Writer.Editing;

/// <summary>
/// Posición real de cada celda en la cuadrícula. Con celdas combinadas, el índice de una celda dentro de su
/// fila no es su columna: las celdas de arriba que bajan ocupan sitio sin aparecer en la fila.
/// </summary>
public sealed class TableGrid
{
    public sealed record Slot(TableCell Cell, int Row, int Column)
    {
        public int Rows => Math.Max(1, Cell.RowSpan);
        public int Columns => Math.Max(1, Cell.ColumnSpan);
        public bool Covers(int row, int column) => row >= Row && row < Row + Rows && column >= Column && column < Column + Columns;
    }

    public TableGrid(TableRowGroup group)
    {
        var taken = new HashSet<(int, int)>();
        for (var r = 0; r < group.Rows.Count; r++)
        {
            var column = 0;
            foreach (var cell in group.Rows[r].Cells)
            {
                while (taken.Contains((r, column))) column++;
                var slot = new Slot(cell, r, column);
                Slots.Add(slot);
                for (var y = 0; y < slot.Rows; y++)
                    for (var x = 0; x < slot.Columns; x++) taken.Add((r + y, column + x));
                column += slot.Columns;
            }
        }
        ColumnCount = Slots.Count == 0 ? 0 : Slots.Max(s => s.Column + s.Columns);
    }

    public List<Slot> Slots { get; } = new();
    public int ColumnCount { get; }

    public Slot? At(int row, int column) => Slots.FirstOrDefault(s => s.Covers(row, column));
    public Slot Of(TableCell cell) => Slots.First(s => s.Cell == cell);

    /// <summary>Índice en la fila donde debe insertarse una celda para quedar en la columna indicada.</summary>
    public int InsertIndex(int row, int column) => Slots.Count(s => s.Row == row && s.Column < column);
}
