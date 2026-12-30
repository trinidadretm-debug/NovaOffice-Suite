using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using NovaOffice.Calc.Engine.Formulas;
using NovaOffice.Calc.Engine.Functions;

namespace NovaOffice.Calc.Engine.IO;

/// <summary>Abre hojas de cálculo de LibreOffice (.ods): valores, fórmulas, formatos, combinadas y medidas.</summary>
public static partial class OdsReader
{
    public static Workbook Read(byte[] bytes)
    {
        var package = new OdfPackage(bytes);
        var body = package.Body?.Element(Odf.Office + "spreadsheet") ?? throw new InvalidDataException("El archivo no es una hoja de cálculo OpenDocument.");
        var wb = new Workbook { Title = package.Title, Author = package.Author };
        var styles = new Dictionary<string, CellStyle>();
        var pending = new List<(Worksheet Sheet, CellRef At, string Formula, object? Value)>();
        foreach (var table in body.Elements(Odf.Table + "table"))
        {
            var name = (string?)table.Attribute(Odf.Table + "name") ?? "";
            var sheet = new Worksheet(name.Length > 0 && wb.ValidateSheetName(name, null) is null ? name : wb.NextSheetName());
            wb.Sheets.Add(sheet);
            ReadSheet(package, table, sheet, styles, pending);
        }
        if (wb.Sheets.Count == 0) wb.Sheets.Add(new Worksheet(wb.NextSheetName()));

        // Las fórmulas, cuando ya existen todas las hojas a las que pueden referirse.
        foreach (var (sheet, at, formula, value) in pending)
        {
            var text = ToExcel(formula);
            var cell = sheet.GetOrCreate(at);
            cell.Value = value;
            var known = FormulaParser.TryParse(text, out var node, out _) && FormulaTransform.Descendants(node!).All(n => n is not FuncNode f || FunctionRegistry.Find(f.Name) is not null);
            cell.Formula = known ? node : new RawNode(text, value);
        }
        wb.Engine.RecalculateAll();
        return wb;
    }

    private static void ReadSheet(OdfPackage package, XElement table, Worksheet sheet, Dictionary<string, CellStyle> styles, List<(Worksheet, CellRef, string, object?)> pending)
    {
        var columnStyles = new Dictionary<int, string>();
        var col = 0;
        foreach (var column in Flatten(table, "table-column"))
        {
            var repeat = Odf.Count(column, Odf.Table + "number-columns-repeated", CellRef.MaxCols);
            var width = Odf.Points(package.Property("table-column", (string?)column.Attribute(Odf.Table + "style-name"), Odf.Style + "column-width"));
            var hidden = (string?)column.Attribute(Odf.Table + "visibility") is "collapse" or "filter";
            var cellStyle = (string?)column.Attribute(Odf.Table + "default-cell-style-name");
            // La última columna se repite hasta el final de la hoja: basta con las primeras.
            for (var i = 0; i < Math.Min(repeat, 200) && col + i < CellRef.MaxCols; i++)
            {
                if (hidden) sheet.ColumnWidths[col + i] = 0;
                else if (width is { } w) sheet.ColumnWidths[col + i] = Math.Round(w * 96 / 72);
                if (cellStyle is not null) columnStyles[col + i] = cellStyle;
            }
            col += repeat;
        }

        var row = 0;
        foreach (var tr in Flatten(table, "table-row"))
        {
            var repeat = Odf.Count(tr, Odf.Table + "number-rows-repeated", CellRef.MaxRows);
            if (row >= CellRef.MaxRows) break;
            var height = Odf.Points(package.Property("table-row", (string?)tr.Attribute(Odf.Table + "style-name"), Odf.Style + "row-height"));
            var hidden = (string?)tr.Attribute(Odf.Table + "visibility") is "collapse" or "filter";
            var cells = tr.Elements().Where(e => e.Name == Odf.Table + "table-cell" || e.Name == Odf.Table + "covered-table-cell").ToList();
            var hasContent = cells.Any(c => c.Attribute(Odf.Office + "value-type") is not null || c.Attribute(Odf.Table + "formula") is not null || c.Elements(Odf.Text + "p").Any());
            // Miles de filas vacías iguales al final de la hoja: sólo se recorren las que tienen algo.
            for (var r = 0; r < Math.Min(repeat, hasContent ? 10000 : 100) && row + r < CellRef.MaxRows; r++)
            {
                if (height is { } h && Math.Abs(h * 96 / 72 - Worksheet.DefaultRowHeight) > 3) sheet.RowHeights[row + r] = Math.Round(h * 96 / 72);
                if (hidden) sheet.HiddenRows.Add(row + r);
                var at = 0;
                foreach (var cell in cells)
                {
                    var times = Odf.Count(cell, Odf.Table + "number-columns-repeated", CellRef.MaxCols);
                    var empty = cell.Attribute(Odf.Office + "value-type") is null && cell.Attribute(Odf.Table + "formula") is null && !cell.HasElements;
                    for (var i = 0; i < Math.Min(times, empty ? 200 : 2000) && at + i < CellRef.MaxCols; i++)
                        ReadCell(package, cell, sheet, new CellRef(row + r, at + i), (string?)cell.Attribute(Odf.Table + "style-name") ?? columnStyles.GetValueOrDefault(at + i), empty && repeat * (long)times > 5000, styles, pending);
                    at += times;
                }
            }
            row += repeat;
        }
    }

    /// <summary>Filas o columnas, también dentro de grupos y de encabezados repetidos.</summary>
    private static IEnumerable<XElement> Flatten(XElement parent, string name)
    {
        foreach (var e in parent.Elements())
        {
            if (e.Name == Odf.Table + name) yield return e;
            else if (e.Name.Namespace == Odf.Table && e.Name.LocalName is "table-header-rows" or "table-rows" or "table-row-group" or "table-header-columns" or "table-columns" or "table-column-group")
                foreach (var inner in Flatten(e, name)) yield return inner;
        }
    }

    private static void ReadCell(OdfPackage package, XElement source, Worksheet sheet, CellRef at, string? styleName, bool filler, Dictionary<string, CellStyle> styles, List<(Worksheet, CellRef, string, object?)> pending)
    {
        if (!at.IsValid) return;
        var style = CellStyle.Default;
        if (styleName is not null && !styles.TryGetValue(styleName, out style!)) styles[styleName] = style = ReadStyle(package, styleName);
        var value = ReadValue(source, ref style);
        var formula = (string?)source.Attribute(Odf.Table + "formula");
        if (value is null && formula is null && (filler || ReferenceEquals(style, CellStyle.Default))) { }
        else sheet.Set(at, new Cell { Value = value, Style = style });
        if (formula is not null) pending.Add((sheet, at, formula, value));

        var rows = Odf.Count(source, Odf.Table + "number-rows-spanned", 10000);
        var cols = Odf.Count(source, Odf.Table + "number-columns-spanned", 1000);
        if (rows * cols > 1 && at.Row + rows <= CellRef.MaxRows && at.Col + cols <= CellRef.MaxCols) sheet.Merges.Add(new RangeRef(at.Row, at.Col, at.Row + rows - 1, at.Col + cols - 1));
    }

    private static object? ReadValue(XElement cell, ref CellStyle style)
    {
        var text = string.Join("\n", cell.Elements(Odf.Text + "p").Select(Odf.PlainText));
        CellStyle With(CellStyle current, string format) => current.NumberFormat == "General" ? current with { NumberFormat = format } : current;
        switch ((string?)cell.Attribute(Odf.Office + "value-type"))
        {
            case "float" or "currency": return Number((string?)cell.Attribute(Odf.Office + "value")) is { } n ? n : text;
            case "percentage":
                style = With(style, "0.00%");
                return Number((string?)cell.Attribute(Odf.Office + "value")) is { } p ? p : text;
            case "boolean": return (string?)cell.Attribute(Odf.Office + "boolean-value") == "true";
            case "date" when DateTime.TryParse((string?)cell.Attribute(Odf.Office + "date-value"), CultureInfo.InvariantCulture, DateTimeStyles.None, out var date) && date.Year >= 1900:
                style = With(style, date.TimeOfDay == TimeSpan.Zero ? "dd/mm/yyyy" : "dd/mm/yyyy hh:mm");
                return Dates.ToSerial(date);
            case "time":
                try
                {
                    var time = XmlConvert.ToTimeSpan((string?)cell.Attribute(Odf.Office + "time-value") ?? "");
                    style = With(style, "hh:mm:ss");
                    return time.TotalDays;
                }
                catch (FormatException) { return text; }
            case null: return text.Length > 0 ? text : null;
            default:
                var literal = (string?)cell.Attribute(Odf.Office + "string-value") ?? text;
                return CalcError.FromCode(literal) is { } error && cell.Attribute(Odf.Table + "formula") is not null ? error : literal;
        }
    }

    private static double? Number(string? text) => double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) && double.IsFinite(d) ? d : null;

    // ─────────────────────────────── Fórmulas ───────────────────────────────

    /// <summary>
    /// «of:=SUM([.A1:.B2];[$Hoja2.C3])» → «SUM(A1:B2,Hoja2!C3)». El texto entre comillas no se toca.
    /// </summary>
    internal static string ToExcel(string formula)
    {
        var start = formula.IndexOf('=');
        var text = start >= 0 && start <= 8 ? formula[(start + 1)..] : formula;
        var sb = new StringBuilder();
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (c == '"')
            {
                var end = i + 1;
                while (end < text.Length && (text[end] != '"' || end + 1 < text.Length && text[end + 1] == '"')) end += text[end] == '"' ? 2 : 1;
                sb.Append(text, i, Math.Min(end + 1, text.Length) - i);
                i = end;
            }
            else if (c == '[')
            {
                // Los nombres de hoja entre comillas simples pueden llevar corchetes.
                var end = i + 1;
                for (var quoted = false; end < text.Length && (quoted || text[end] != ']'); end++) if (text[end] == '\'') quoted = !quoted;
                sb.Append(Reference(text[(i + 1)..Math.Min(end, text.Length)]));
                i = end;
            }
            else sb.Append(c switch { ';' => ',', '~' => ',', '!' => ' ', _ => c }); // unión e intersección
        }
        return Legacy().Replace(sb.ToString(), "");
    }

    private static string Reference(string reference)
    {
        var m = Address().Match(reference);
        if (!m.Success) return "#REF!";
        var sheet = m.Groups["s"].Value.TrimStart('$');
        var prefix = sheet.Length == 0 ? "" : sheet + "!";
        return prefix + m.Groups["a"].Value + (m.Groups["b"].Success ? ":" + m.Groups["b"].Value : "");
    }

    [GeneratedRegex(@"^(?<s>\$?(?:'(?:[^']|'')*'|[^.'\]]*))\.(?<a>\$?[A-Za-z]+\$?\d+|\$?[A-Za-z]+|\$?\d+)(?::(?:\$?(?:'(?:[^']|'')*'|[^.'\]]*))\.(?<b>\$?[A-Za-z]+\$?\d+|\$?[A-Za-z]+|\$?\d+))?$")]
    private static partial Regex Address();

    [GeneratedRegex(@"\b(?:COM\.MICROSOFT\.|ORG\.LIBREOFFICE\.|ORG\.OPENOFFICE\.)(?=[A-Z])")]
    private static partial Regex Legacy();

    // ─────────────────────────────── Estilos ───────────────────────────────

    private static CellStyle ReadStyle(OdfPackage p, string name)
    {
        string? Prop(XName property) => p.Property("table-cell", name, property);
        var style = CellStyle.Default;
        style = style with
        {
            FontFamily = (Prop(Odf.Style + "font-name") ?? Prop(Odf.Fo + "font-family"))?.Trim('\'') ?? style.FontFamily,
            FontSize = Odf.Points(Prop(Odf.Fo + "font-size")) is { } size and > 0 ? size : style.FontSize,
            Bold = Prop(Odf.Fo + "font-weight") is "bold" or "600" or "700" or "800" or "900",
            Italic = Prop(Odf.Fo + "font-style") is "italic" or "oblique",
            Underline = Prop(Odf.Style + "text-underline-style") is not (null or "none"),
            Strike = Prop(Odf.Style + "text-line-through-style") is not (null or "none"),
            FontColor = Odf.Color(Prop(Odf.Fo + "color")) ?? style.FontColor,
            Fill = Odf.Color(Prop(Odf.Fo + "background-color")),
            HAlign = Prop(Odf.Fo + "text-align") switch { "center" => HAlign.Center, "end" or "right" => HAlign.Right, "start" or "left" => HAlign.Left, _ => HAlign.General },
            VAlign = Prop(Odf.Style + "vertical-align") switch { "top" => VAlign.Top, "middle" => VAlign.Center, _ => VAlign.Bottom },
            Wrap = Prop(Odf.Fo + "wrap-option") == "wrap",
        };
        var borders = Borders.None;
        string? color = null;
        foreach (var (side, flag) in new[] { ("-left", Borders.Left), ("-top", Borders.Top), ("-right", Borders.Right), ("-bottom", Borders.Bottom) })
            if ((Prop(Odf.Fo + ("border" + side)) ?? Prop(Odf.Fo + "border")) is { } line && !line.Contains("none") && Odf.Points(line.Split(' ')[0]) is not 0)
            {
                borders |= flag;
                color ??= Odf.Color(line.Split(' ')[^1]);
            }
        if (borders != Borders.None) style = style with { Borders = borders, BorderColor = color ?? "#000000" };
        var data = p.Chain("table-cell", name).Select(s => (string?)s.Attribute(Odf.Style + "data-style-name")).FirstOrDefault(d => d is not null);
        if (data is not null) style = style with { NumberFormat = NumberFormat(p, data) };
        return style == CellStyle.Default ? CellStyle.Default : style;
    }

    private static string NumberFormat(OdfPackage p, string name)
    {
        var style = new[] { "number-style", "currency-style", "percentage-style", "date-style", "time-style", "text-style", "boolean-style" }.Select(f => p.Find(f, name)).FirstOrDefault(s => s is not null);
        if (style is null) return "General";
        if (style.Name.LocalName == "text-style") return "@";
        var sb = new StringBuilder();
        foreach (var e in style.Elements())
        {
            var isLong = (string?)e.Attribute(Odf.Number + "style") == "long";
            switch (e.Name.LocalName)
            {
                case "number":
                    var decimals = int.TryParse((string?)e.Attribute(Odf.Number + "decimal-places"), out var d) ? Math.Clamp(d, 0, 15) : -1;
                    if (decimals < 0) { if (style.Elements().Count() == 1) return "General"; decimals = 0; }
                    var digits = int.TryParse((string?)e.Attribute(Odf.Number + "min-integer-digits"), out var m) ? Math.Clamp(m, 1, 15) : 1;
                    sb.Append((string?)e.Attribute(Odf.Number + "grouping") == "true" ? "#,##" : "").Append('0', digits);
                    if (decimals > 0) sb.Append('.').Append('0', decimals);
                    break;
                case "scientific-number": return "0.00E+00";
                case "text": sb.Append(Literal(e.Value)); break;
                case "currency-symbol": sb.Append('"').Append(e.Value.Replace("\"", "")).Append('"'); break;
                case "day": sb.Append(isLong ? "dd" : "d"); break;
                case "month": sb.Append((string?)e.Attribute(Odf.Number + "textual") == "true" ? isLong ? "mmmm" : "mmm" : isLong ? "mm" : "m"); break;
                case "year": sb.Append(isLong ? "yyyy" : "yy"); break;
                case "day-of-week": sb.Append(isLong ? "dddd" : "ddd"); break;
                case "hours": sb.Append(isLong ? "hh" : "h"); break;
                case "minutes": sb.Append(isLong ? "mm" : "m"); break;
                case "seconds": sb.Append(isLong ? "ss" : "s"); break;
                case "am-pm": sb.Append("AM/PM"); break;
            }
        }
        return sb.Length > 0 ? sb.ToString() : "General";
    }

    private static string Literal(string text) => text.All(c => " -/:,.%()$".Contains(c)) ? text : "\"" + text.Replace("\"", "") + "\"";
}
