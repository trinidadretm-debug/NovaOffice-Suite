using System.Globalization;
using System.Text;
using NovaOffice.Calc.Engine;
using NovaOffice.Calc.Engine.Formulas;
using NovaOffice.Calc.ViewModels;
using NovaOffice.Core.Modules;

namespace NovaOffice.Calc.Views;

/// <summary>
/// El asistente de IA en NovaCalc: texto de las celdas, fórmulas de la celda activa y datos de la
/// selección. Cada cambio pasa por <see cref="CalcViewModel.Change"/>: un paso que se deshace con Ctrl+Z.
/// </summary>
public sealed class CalcAssistant(CalcViewModel vm) : IAssistantTarget, IFormulaAssistantTarget
{
    private List<CellRef>? _segments;

    private Worksheet Sheet => vm.ActiveSheet;
    private RangeRef Selection => vm.Grid.Selection;
    private CellRef Active => vm.Grid.Active;

    public bool HasTextSelection => !Selection.IsSingleCell;
    public bool CanReplaceSelection => true;

    private RangeRef? Used => Sheet.UsedRange;

    private RangeRef Clamp(RangeRef range)
    {
        if (Used is not { } used) return range;
        return new RangeRef(Math.Max(range.Row1, used.Row1), Math.Max(range.Col1, used.Col1), Math.Min(range.Row2, used.Row2), Math.Min(range.Col2, used.Col2));
    }

    private static string Display(Worksheet sheet, CellRef c) => SheetOps.DisplayText(sheet, c);

    private string Table(RangeRef range, int maxRows)
    {
        var sb = new StringBuilder();
        var r = Clamp(range);
        for (var row = r.Row1; row <= r.Row2 && row < r.Row1 + maxRows; row++)
        {
            var cells = new List<string>();
            for (var col = r.Col1; col <= r.Col2; col++) cells.Add(Display(Sheet, new CellRef(row, col)).Replace('\t', ' ').Replace('\n', ' '));
            if (cells.All(c => c.Length == 0)) continue;
            sb.AppendLine(string.Join('\t', cells));
        }
        return sb.ToString();
    }

    public string GetSelectedText() => Selection.IsSingleCell ? Display(Sheet, Active) : Table(Selection, 200);

    public string GetDocumentText(int maxChars)
    {
        var text = Used is { } used ? $"Hoja «{Sheet.Name}» ({used}):\n" + Table(used, 300) : "";
        return text.Length > maxChars ? text[..maxChars] : text;
    }

    /// <summary>Escribe en la celda activa (si es varias líneas, una por fila hacia abajo).</summary>
    public void InsertText(string text)
    {
        var lines = text.Replace("\r", "").Split('\n').Where(l => l.Length > 0).ToList();
        if (lines.Count == 0) return;
        var start = Active;
        var cells = Enumerable.Range(0, lines.Count).Select(i => new CellRef(start.Row + i, start.Col)).ToList();
        vm.Change("Insertar texto de la IA", cells, () =>
        {
            for (var i = 0; i < lines.Count; i++)
                vm.Workbook.Engine.SetInput(Sheet, cells[i], lines[i].StartsWith('=') ? lines[i] : "'" + lines[i]);
        });
    }

    public void ReplaceSelection(string text) => InsertText(text);

    private IEnumerable<CellRef> TextCells(bool selectionOnly)
    {
        var range = selectionOnly && !Selection.IsSingleCell ? Clamp(Selection) : Used ?? RangeRef.Single(Active);
        for (var row = range.Row1; row <= range.Row2; row++)
        for (var col = range.Col1; col <= range.Col2; col++)
        {
            var c = new CellRef(row, col);
            if (Sheet.Get(c) is { HasFormula: false, Value: string s } && s.Trim().Length > 0) yield return c;
        }
    }

    public int ApplyCorrections(IReadOnlyList<TextCorrection> corrections, bool selectionOnly)
    {
        var cells = TextCells(selectionOnly).ToList();
        var applied = 0;
        vm.Change("Correcciones de la IA", cells, () =>
        {
            foreach (var correction in corrections)
            foreach (var c in cells)
            {
                var cell = Sheet.Get(c)!;
                var text = (string)cell.Value!;
                var index = text.IndexOf(correction.Original, StringComparison.Ordinal);
                if (index < 0) continue;
                var copy = cell.Clone();
                copy.Value = text[..index] + correction.Replacement + text[(index + correction.Original.Length)..];
                Sheet.Set(c, copy);
                applied++;
                break;
            }
            vm.Workbook.Engine.RecalculateAll();
        });
        return applied;
    }

    public IReadOnlyList<string> GetTranslationSegments(bool selectionOnly)
    {
        _segments = TextCells(selectionOnly).ToList();
        return _segments.Select(c => (string)Sheet.Get(c)!.Value!).ToList();
    }

    public void ApplyTranslation(IReadOnlyList<string> translated, bool selectionOnly)
    {
        if (_segments is null || _segments.Count != translated.Count) throw new InvalidOperationException("La hoja cambió durante la traducción. Vuelva a traducir.");
        var cells = _segments;
        vm.Change("Traducir", cells, () =>
        {
            for (var i = 0; i < cells.Count; i++)
            {
                if (Sheet.Get(cells[i]) is not { } cell) continue;
                var copy = cell.Clone();
                copy.Value = AssistantSegments.Strip(translated[i]);
                Sheet.Set(cells[i], copy);
            }
            vm.Workbook.Engine.RecalculateAll();
        });
        _segments = null;
    }

    // ───────────── Fórmulas ─────────────

    public string ActiveCellAddress => Active.ToString();

    public string? ActiveCellFormula => Sheet.Get(Active) is { HasFormula: true } cell ? CalcEngine.EditText(cell) : null;

    public string DescribeSheet(int maxRows)
    {
        if (Used is not { } used) return "(la hoja está vacía)";
        var sb = new StringBuilder();
        sb.AppendLine($"Hoja «{Sheet.Name}», área usada {used}.");
        for (var row = used.Row1; row <= used.Row2 && row < used.Row1 + maxRows; row++)
        {
            var parts = new List<string>();
            for (var col = used.Col1; col <= used.Col2 && col < used.Col1 + 26; col++)
            {
                var c = new CellRef(row, col);
                var text = Display(Sheet, c);
                if (text.Length > 0) parts.Add($"{c}={text}");
            }
            if (parts.Count > 0) sb.AppendLine(string.Join("; ", parts));
        }
        if (used.Row2 >= used.Row1 + maxRows) sb.AppendLine(string.Create(CultureInfo.InvariantCulture, $"… hasta la fila {used.Row2 + 1}."));
        return sb.ToString();
    }

    public string SelectionAsTable(int maxRows) => Table(Selection.IsSingleCell ? Used ?? Selection : Selection, maxRows);

    public void SetActiveCellFormula(string formula)
    {
        var error = vm.Commit(Active, formula.StartsWith('=') ? formula : "=" + formula);
        if (error is not null) throw new InvalidOperationException(error);
    }
}
