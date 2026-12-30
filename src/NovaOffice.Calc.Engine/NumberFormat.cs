using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using NovaOffice.Calc.Engine.Functions;

namespace NovaOffice.Calc.Engine;

/// <summary>Texto ya formateado y, si el formato lo indica ([Rojo]), su color.</summary>
public readonly record struct FormattedValue(string Text, string? Color, bool AlignRight);

/// <summary>
/// Formatos de número al estilo Excel: General, 0, 0.00, #,##0.00, "RD$"#,##0.00, 0%, 0.00E+00,
/// fechas (dd/mm/yyyy, d-mmm-yy, mmmm yyyy, hh:mm…), secciones positivo;negativo;cero;texto y colores.
/// </summary>
public static partial class NumberFormatter
{
    public static readonly IReadOnlyList<(string Name, string Code)> Presets = new[]
    {
        ("General", "General"),
        ("Número", "#,##0.00"),
        ("Número sin decimales", "#,##0"),
        ("Moneda (RD$)", "\"RD$\"#,##0.00"),
        ("Moneda (US$)", "\"US$\"#,##0.00"),
        ("Moneda (€)", "#,##0.00 \"€\""),
        ("Contabilidad (RD$)", "\"RD$\"#,##0.00;[Red]-\"RD$\"#,##0.00"),
        ("Porcentaje", "0%"),
        ("Porcentaje con decimales", "0.00%"),
        ("Fecha corta", "dd/mm/yyyy"),
        ("Fecha larga", "dddd, d \"de\" mmmm \"de\" yyyy"),
        ("Mes y año", "mmmm yyyy"),
        ("Hora", "hh:mm"),
        ("Fecha y hora", "dd/mm/yyyy hh:mm"),
        ("Científico", "0.00E+00"),
        ("Texto", "@"),
    };

    private static readonly string[] Months = CultureInfo.GetCultureInfo("es-DO").DateTimeFormat.MonthNames;
    private static readonly string[] Days = CultureInfo.GetCultureInfo("es-DO").DateTimeFormat.DayNames;

    public static bool IsDateFormat(string format)
    {
        if (format is "General" or "@") return false;
        var stripped = Quoted().Replace(format, "");
        stripped = Brackets().Replace(stripped, "");
        return stripped.IndexOfAny(new[] { 'd', 'y', 'h', 's' }) >= 0 || (stripped.Contains('m') && !stripped.Contains('0') && !stripped.Contains('#'));
    }

    public static FormattedValue Format(object? value, string format)
    {
        switch (value)
        {
            case null: return new FormattedValue("", null, false);
            case CalcError e: return new FormattedValue(e.Display, null, false);
            case bool b: return new FormattedValue(b ? "VERDADERO" : "FALSO", null, false);
            case string s:
            {
                var sections = Split(format);
                if (sections.Count == 4) return new FormattedValue(sections[3].Replace("@", s).Replace("\"", ""), null, false);
                return new FormattedValue(s, null, false);
            }
            case double d: return FormatNumber(d, format);
            default: return new FormattedValue(value.ToString() ?? "", null, false);
        }
    }

    private static FormattedValue FormatNumber(double d, string format)
    {
        if (string.IsNullOrEmpty(format) || format.Equals("General", StringComparison.OrdinalIgnoreCase))
            return new FormattedValue(V.FormatGeneral(d), null, true);
        if (format == "@") return new FormattedValue(V.FormatGeneral(d), null, false);

        var sections = Split(format);
        string section;
        var value = d;
        if (sections.Count >= 3 && d == 0) section = sections[2];
        else if (sections.Count >= 2 && d < 0)
        {
            section = sections[1];
            value = -d; // la sección negativa ya trae su signo si lo quiere
        }
        else section = sections[0];

        string? color = null;
        var colorMatch = ColorTag().Match(section);
        if (colorMatch.Success)
        {
            color = colorMatch.Groups[1].Value.ToLowerInvariant() switch
            {
                "red" or "rojo" => "#C00000", "blue" or "azul" => "#0000FF", "green" or "verde" => "#00B050",
                "yellow" or "amarillo" => "#FFC000", "magenta" => "#FF00FF", "cyan" => "#00B0F0", _ => null,
            };
        }
        section = Brackets().Replace(section, "");

        if (IsDateFormat(section)) return new FormattedValue(FormatDate(value, section), color, true);
        // Con una sola sección el signo va delante de todo («-RD$1,500.00»), no entre la moneda y el número.
        var text = FormatNumeric(Math.Abs(value), section);
        if (sections.Count == 1 && d < 0) text = "-" + text;
        return new FormattedValue(text, color, true);
    }

    private static List<string> Split(string format)
    {
        var parts = new List<string>();
        var sb = new StringBuilder();
        var inQuote = false;
        foreach (var c in format)
        {
            if (c == '"') inQuote = !inQuote;
            if (c == ';' && !inQuote)
            {
                parts.Add(sb.ToString());
                sb.Clear();
            }
            else sb.Append(c);
        }
        parts.Add(sb.ToString());
        return parts;
    }

    private static string FormatNumeric(double value, string section)
    {
        // Separar literales ("RD$", \x, espacios) de la parte numérica.
        var percent = section.Count(c => c == '%') - QuotedCount(section, '%');
        for (var i = 0; i < percent; i++) value *= 100;

        var sb = new StringBuilder();
        var pattern = new StringBuilder();
        var prefix = new StringBuilder();
        var suffix = new StringBuilder();
        var seenDigit = false;
        var i2 = 0;
        while (i2 < section.Length)
        {
            var c = section[i2];
            if (c == '"')
            {
                var end = section.IndexOf('"', i2 + 1);
                if (end < 0) end = section.Length;
                (seenDigit ? suffix : prefix).Append(section, i2 + 1, end - i2 - 1);
                i2 = end + 1;
                continue;
            }
            if (c == '\\' && i2 + 1 < section.Length)
            {
                (seenDigit ? suffix : prefix).Append(section[i2 + 1]);
                i2 += 2;
                continue;
            }
            if (c is '_' or '*') { i2 += 2; (seenDigit ? suffix : prefix).Append(' '); continue; }
            if (c is '0' or '#' or '?' or ',' or '.' || (c is 'E' or 'e' && seenDigit))
            {
                if (suffix.Length > 0 && seenDigit && c is not ('E' or 'e')) { pattern.Append(suffix); suffix.Clear(); }
                pattern.Append(c);
                if (c is 'E' or 'e')
                {
                    if (i2 + 1 < section.Length && section[i2 + 1] is '+' or '-') pattern.Append(section[++i2]);
                }
                seenDigit = true;
                i2++;
                continue;
            }
            (seenDigit ? suffix : prefix).Append(c);
            i2++;
        }

        var numberPattern = pattern.ToString();
        string body;
        if (numberPattern.Length == 0) body = "";
        else if (numberPattern.Contains('E') || numberPattern.Contains('e'))
            body = value.ToString(numberPattern.Replace('e', 'E'), CultureInfo.InvariantCulture);
        else
        {
            // Escalado por comas finales (#,##0, = miles).
            var trimmed = numberPattern.TrimEnd(',');
            for (var k = trimmed.Length; k < numberPattern.Length; k++) value /= 1000;
            var decimals = trimmed.Contains('.') ? trimmed[(trimmed.IndexOf('.') + 1)..] : "";
            var minDec = decimals.Count(c => c == '0');
            var maxDec = decimals.Count(c => c is '0' or '#' or '?');
            var integer = trimmed.Contains('.') ? trimmed[..trimmed.IndexOf('.')] : trimmed;
            var grouping = integer.Contains(',');
            var minInt = integer.Count(c => c == '0');
            var rounded = Functions.Helpers.RoundAway(value, maxDec);
            var fmt = grouping ? "#,##" + new string('0', Math.Max(1, minInt))
                : minInt == 0 ? "#" : new string('0', minInt);
            if (maxDec > 0) fmt += "." + new string('0', minDec) + new string('#', maxDec - minDec);
            body = rounded.ToString(fmt, CultureInfo.InvariantCulture);
            if (body.Length == 0 || body == ".") body = minInt == 0 && maxDec == 0 ? "" : "0";
            if (body.StartsWith('.')) body = (minInt > 0 ? "0" : "") + body;
        }

        return prefix + body + suffix;
    }

    private static int QuotedCount(string s, char c)
    {
        var count = 0;
        var inQuote = false;
        foreach (var ch in s)
        {
            if (ch == '"') inQuote = !inQuote;
            else if (ch == c && inQuote) count++;
        }
        return count;
    }

    private static string FormatDate(double serial, string section)
    {
        DateTime date;
        try { date = Dates.ToDate(serial); }
        catch (Formulas.CalcErrorException) { return new string('#', 8); }

        var sb = new StringBuilder();
        var hasAmPm = section.Contains("AM/PM", StringComparison.OrdinalIgnoreCase) || section.Contains("a.m./p.m.", StringComparison.OrdinalIgnoreCase);
        var i = 0;
        var lastWasHour = false;
        while (i < section.Length)
        {
            var c = section[i];
            if (c == '"')
            {
                var end = section.IndexOf('"', i + 1);
                if (end < 0) end = section.Length;
                sb.Append(section, i + 1, end - i - 1);
                i = end + 1;
                continue;
            }
            if (c == '\\' && i + 1 < section.Length) { sb.Append(section[i + 1]); i += 2; continue; }
            if (c == '[' && section.IndexOf(']', i) is var close and > 0)
            {
                // Tiempo acumulado: [h] cuenta todas las horas, también las que pasan de 24.
                var seconds = Math.Floor(Math.Round(serial * 86400, 3));
                var total = char.ToLowerInvariant(section[i + 1]) switch { 'h' => Math.Floor(seconds / 3600), 'm' => Math.Floor(seconds / 60), _ => seconds };
                sb.Append(total.ToString(new string('0', close - i - 1), CultureInfo.InvariantCulture));
                lastWasHour = char.ToLowerInvariant(section[i + 1]) == 'h';
                i = close + 1;
                continue;
            }
            if (section.Length - i >= 5 && section.Substring(i, 5).Equals("AM/PM", StringComparison.OrdinalIgnoreCase))
            {
                sb.Append(date.Hour < 12 ? "a. m." : "p. m.");
                i += 5;
                continue;
            }
            var run = 1;
            while (i + run < section.Length && char.ToLowerInvariant(section[i + run]) == char.ToLowerInvariant(c)) run++;
            switch (char.ToLowerInvariant(c))
            {
                case 'y':
                    sb.Append(run <= 2 ? (date.Year % 100).ToString("00") : date.Year.ToString());
                    break;
                case 'm':
                    var isMinute = lastWasHour || (i + run < section.Length && NextIsSeconds(section, i + run));
                    if (isMinute && run <= 2) sb.Append(run == 1 ? date.Minute.ToString() : date.Minute.ToString("00"));
                    else sb.Append(run switch
                    {
                        1 => date.Month.ToString(),
                        2 => date.Month.ToString("00"),
                        3 => Months[date.Month - 1][..3],
                        5 => Months[date.Month - 1][..1].ToUpperInvariant(),
                        _ => Months[date.Month - 1],
                    });
                    break;
                case 'd':
                    sb.Append(run switch
                    {
                        1 => date.Day.ToString(),
                        2 => date.Day.ToString("00"),
                        3 => Days[(int)date.DayOfWeek][..3],
                        _ => Days[(int)date.DayOfWeek],
                    });
                    break;
                case 'h':
                    var hour = hasAmPm ? (date.Hour % 12 == 0 ? 12 : date.Hour % 12) : date.Hour;
                    sb.Append(run == 1 ? hour.ToString() : hour.ToString("00"));
                    lastWasHour = true;
                    i += run;
                    continue;
                case 's':
                    sb.Append(run == 1 ? date.Second.ToString() : date.Second.ToString("00"));
                    break;
                default:
                    sb.Append(section, i, run);
                    break;
            }
            if (char.ToLowerInvariant(c) is not (':' or ' ')) lastWasHour = false;
            i += run;
        }
        return sb.ToString();
    }

    private static bool NextIsSeconds(string s, int from)
    {
        for (var i = from; i < s.Length; i++)
        {
            if (char.ToLowerInvariant(s[i]) == 's') return true;
            if (char.IsLetter(s[i])) return false;
        }
        return false;
    }

    [GeneratedRegex("\"[^\"]*\"")]
    private static partial Regex Quoted();

    // Colores, condiciones e idioma entre corchetes; [h], [mm] y [ss] (tiempo acumulado) no son adornos.
    [GeneratedRegex(@"\[(?!(?:h+|m+|s+)\])[^\]]*\]", RegexOptions.IgnoreCase)]
    private static partial Regex Brackets();

    [GeneratedRegex(@"\[(Red|Blue|Green|Yellow|Magenta|Cyan|Rojo|Azul|Verde|Amarillo)\]", RegexOptions.IgnoreCase)]
    private static partial Regex ColorTag();
}

/// <summary>Interpreta lo que el usuario escribe en una celda.</summary>
public static class InputParser
{
    private static readonly string[] DateFormats =
    {
        "d/M/yyyy", "d/M/yy", "d-M-yyyy", "d-M-yy", "yyyy-M-d", "d/M", "d-MMM-yyyy", "d-MMM-yy", "d MMM yyyy", "d MMMM yyyy",
        "d/M/yyyy H:mm", "d/M/yyyy H:mm:ss", "yyyy-M-d H:mm", "yyyy-MM-ddTHH:mm:ss",
    };

    private static readonly string[] TimeFormats = { "H:mm", "H:mm:ss", "h:mm tt", "h:mm:ss tt" };

    /// <summary>Convierte el texto en número, fecha, lógico o texto. Sugiere un formato (moneda, %, fecha).</summary>
    public static object? Parse(string input, out string? suggestedFormat)
    {
        suggestedFormat = null;
        if (input.StartsWith('\'')) return input[1..];
        var t = input.Trim();
        if (t.Length == 0) return null;
        if (t.Equals("VERDADERO", StringComparison.OrdinalIgnoreCase) || t.Equals("TRUE", StringComparison.OrdinalIgnoreCase)) return true;
        if (t.Equals("FALSO", StringComparison.OrdinalIgnoreCase) || t.Equals("FALSE", StringComparison.OrdinalIgnoreCase)) return false;
        if (CalcError.FromCode(t) is { } error) return error;
        if (TryParseNumber(t, out var number, out suggestedFormat)) return number;
        if (TryParseDate(t, out var serial, out suggestedFormat)) return serial;
        return input;
    }

    /// <summary>Números en formato dominicano: 1,234.56 · 15% · RD$1,500 · US$ 20 · (300) · 1.5E3.</summary>
    public static bool TryParseNumber(string text, out double value, out string? format)
    {
        value = 0;
        format = null;
        var t = text.Trim();
        if (t.Length == 0) return false;

        var negative = false;
        if (t.StartsWith('(') && t.EndsWith(')')) { negative = true; t = t[1..^1].Trim(); }
        if (t.StartsWith('-')) { negative = !negative; t = t[1..].Trim(); }
        else if (t.StartsWith('+')) t = t[1..].Trim();

        foreach (var (symbol, fmt) in new[] { ("RD$", "\"RD$\"#,##0.00"), ("US$", "\"US$\"#,##0.00"), ("$", "\"RD$\"#,##0.00"), ("€", "#,##0.00 \"€\"") })
        {
            if (t.StartsWith(symbol, StringComparison.OrdinalIgnoreCase)) { t = t[symbol.Length..].Trim(); format = fmt; break; }
            if (t.EndsWith(symbol, StringComparison.OrdinalIgnoreCase)) { t = t[..^symbol.Length].Trim(); format = fmt; break; }
        }
        if (t.StartsWith('-') && format is not null) { negative = !negative; t = t[1..].Trim(); }

        var percent = false;
        if (t.EndsWith('%')) { percent = true; t = t[..^1].Trim(); format = t.Contains('.') ? "0.00%" : "0%"; }
        if (t.Length == 0 || !(char.IsDigit(t[0]) || t[0] == '.')) { format = null; return false; }

        // Separador de miles: comas sólo en grupos de 3.
        if (t.Contains(','))
        {
            var integerPart = t.Contains('.') ? t[..t.IndexOf('.')] : t;
            var groups = integerPart.Split(',');
            if (groups.Skip(1).Any(g => g.Length != 3) || groups[0].Length is 0 or > 3) { format = null; return false; }
            t = t.Replace(",", "");
            format ??= t.Contains('.') ? "#,##0.00" : "#,##0";
        }

        if (!double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out value)) { format = null; return false; }
        if (percent) value /= 100;
        if (negative) value = -value;
        return true;
    }

    public static bool TryParseDate(string text, out double serial, out string? format)
    {
        serial = 0;
        format = null;
        var culture = CultureInfo.GetCultureInfo("es-DO");
        var t = text.Trim();
        if (DateTime.TryParseExact(t, TimeFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out var time))
        {
            serial = time.TimeOfDay.TotalDays;
            format = t.Count(c => c == ':') == 2 ? "hh:mm:ss" : "hh:mm";
            return true;
        }
        if (!t.Any(char.IsDigit) || !(t.Contains('/') || t.Contains('-') || t.Contains(' '))) return false;
        if (DateTime.TryParseExact(t, DateFormats, culture, DateTimeStyles.AllowWhiteSpaces, out var date)
            || DateTime.TryParseExact(t, DateFormats, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out date))
        {
            if (date.Year < 1900) return false;
            serial = Dates.ToSerial(date);
            format = date.TimeOfDay.TotalSeconds > 0 ? "dd/mm/yyyy hh:mm" : "dd/mm/yyyy";
            return true;
        }
        return false;
    }

    /// <summary>¿Este texto se interpretaría como otra cosa si se escribiera tal cual? (para anteponer ').</summary>
    public static bool LooksNonText(string s) => Parse(s, out _) is not string || s.StartsWith('=');
}
