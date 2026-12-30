using System.Globalization;
using NovaOffice.Calc.Engine.Formulas;
using static NovaOffice.Calc.Engine.Functions.FunctionRegistry;

namespace NovaOffice.Calc.Engine.Functions;

/// <summary>Fechas como números de serie de Excel (1 = 1/1/1900).</summary>
public static class Dates
{
    public static DateTime ToDate(double serial)
    {
        if (serial < 0 || serial > 2958465) throw new CalcErrorException(CalcError.Num);
        return DateTime.FromOADate(serial < 61 && serial >= 1 ? serial + 1 : serial);
    }

    public static double ToSerial(DateTime date)
    {
        var s = date.ToOADate();
        return s < 61 ? s - 1 : s;
    }
}

internal static class DateFunctions
{
    private static DateTime D(Args a, int i) => Dates.ToDate(Math.Floor(a.Number(i)));

    public static IEnumerable<FunctionDef> Defs()
    {
        const string C = "Fecha y hora";
        yield return F("TODAY", "HOY", 0, 0, C, "HOY()", "Fecha de hoy.", a => Dates.ToSerial(a.Context.Engine.Now().Date), isVolatile: true);
        yield return F("NOW", "AHORA", 0, 0, C, "AHORA()", "Fecha y hora actuales.", a => Dates.ToSerial(a.Context.Engine.Now()), isVolatile: true);
        yield return F("DATE", "FECHA", 3, 3, C, "FECHA(año, mes, día)", "Construye una fecha.", a =>
        {
            var y = a.Int(0);
            if (y < 1900) y += 1900;
            var date = new DateTime(Math.Clamp(y, 1900, 9999), 1, 1).AddMonths(a.Int(1) - 1).AddDays(a.Int(2) - 1);
            return Dates.ToSerial(date);
        });
        yield return F("TIME", "NSHORA", 3, 3, C, "NSHORA(hora, minuto, segundo)", "Construye una hora.", a =>
        {
            var total = a.Number(0) * 3600 + a.Number(1) * 60 + a.Number(2);
            return total < 0 ? CalcError.Num : total % 86400 / 86400;
        });
        yield return F("YEAR", "AÑO", 1, 1, C, "AÑO(fecha)", "Año de una fecha.", a => (double)D(a, 0).Year);
        yield return F("MONTH", "MES", 1, 1, C, "MES(fecha)", "Mes de una fecha (1-12).", a => (double)D(a, 0).Month);
        yield return F("DAY", "DIA", 1, 1, C, "DIA(fecha)", "Día del mes.", a => (double)D(a, 0).Day);
        yield return F("HOUR", "HORA", 1, 1, C, "HORA(hora)", "Hora (0-23).", a => (double)Dates.ToDate(a.Number(0)).Hour);
        yield return F("MINUTE", "MINUTO", 1, 1, C, "MINUTO(hora)", "Minutos (0-59).", a => (double)Dates.ToDate(a.Number(0)).Minute);
        yield return F("SECOND", "SEGUNDO", 1, 1, C, "SEGUNDO(hora)", "Segundos (0-59).", a => (double)Math.Round(Dates.ToDate(a.Number(0)).TimeOfDay.TotalSeconds % 60));
        yield return F("WEEKDAY", "DIASEM", 1, 2, C, "DIASEM(fecha, [tipo])", "Día de la semana (1=domingo por defecto).", a =>
        {
            var dow = (int)D(a, 0).DayOfWeek; // 0 = domingo
            return a.Int(1, 1) switch
            {
                1 or 17 => (double)(dow + 1),
                2 or 11 => (double)(dow == 0 ? 7 : dow),
                3 => (double)(dow == 0 ? 6 : dow - 1),
                _ => CalcError.Num,
            };
        });
        yield return F("WEEKNUM", "NUM.DE.SEMANA", 1, 2, C, "NUM.DE.SEMANA(fecha, [tipo])", "Número de semana del año.", a =>
        {
            var date = D(a, 0);
            var first = a.Int(1, 1) == 2 ? DayOfWeek.Monday : DayOfWeek.Sunday;
            return (double)CultureInfo.InvariantCulture.Calendar.GetWeekOfYear(date, CalendarWeekRule.FirstDay, first);
        });
        yield return F("ISOWEEKNUM", "ISO.NUM.DE.SEMANA", 1, 1, C, "ISO.NUM.DE.SEMANA(fecha)", "Semana ISO 8601.", a => (double)ISOWeek.GetWeekOfYear(D(a, 0)));
        yield return F("DAYS", "DIAS", 2, 2, C, "DIAS(fecha_final, fecha_inicial)", "Días entre dos fechas.", a => Math.Floor(a.Number(0)) - Math.Floor(a.Number(1)));
        yield return F("DAYS360", "DIAS360", 2, 3, C, "DIAS360(fecha_inicial, fecha_final, [método])", "Días entre fechas con año de 360 días.", a =>
        {
            var s = D(a, 0);
            var e = D(a, 1);
            var european = a.Bool(2, false);
            int d1 = s.Day, d2 = e.Day;
            if (european)
            {
                if (d1 == 31) d1 = 30;
                if (d2 == 31) d2 = 30;
            }
            else
            {
                if (d1 == 31 || (s.Month == 2 && d1 == DateTime.DaysInMonth(s.Year, 2))) d1 = 30;
                if (d2 == 31 && d1 >= 30) d2 = 30;
            }
            return (double)((e.Year - s.Year) * 360 + (e.Month - s.Month) * 30 + (d2 - d1));
        });
        yield return F("NETWORKDAYS", "DIAS.LAB", 2, 3, C, "DIAS.LAB(fecha_inicial, fecha_final, [festivos])", "Días laborables (lunes a viernes) entre dos fechas.", a =>
        {
            var s = D(a, 0);
            var e = D(a, 1);
            var holidays = Holidays(a, 2);
            var sign = 1;
            if (e < s) { (s, e) = (e, s); sign = -1; }
            var count = 0;
            for (var d = s; d <= e; d = d.AddDays(1))
                if (IsWorkday(d, holidays)) count++;
            return (double)(sign * count);
        });
        yield return F("WORKDAY", "DIA.LAB", 2, 3, C, "DIA.LAB(fecha_inicial, días, [festivos])", "Fecha tras sumar días laborables.", a =>
        {
            var d = D(a, 0);
            var days = a.Int(1);
            var holidays = Holidays(a, 2);
            var step = Math.Sign(days);
            while (days != 0)
            {
                d = d.AddDays(step);
                if (IsWorkday(d, holidays)) days -= step;
            }
            return Dates.ToSerial(d);
        });
        yield return F("EOMONTH", "FIN.MES", 2, 2, C, "FIN.MES(fecha_inicial, meses)", "Último día del mes, n meses después.", a =>
        {
            var d = D(a, 0).AddMonths(a.Int(1));
            return Dates.ToSerial(new DateTime(d.Year, d.Month, DateTime.DaysInMonth(d.Year, d.Month)));
        });
        yield return F("EDATE", "FECHA.MES", 2, 2, C, "FECHA.MES(fecha_inicial, meses)", "Misma fecha n meses después.", a => Dates.ToSerial(D(a, 0).AddMonths(a.Int(1))));
        yield return F("DATEDIF", "SIFECHA", 3, 3, C, "SIFECHA(fecha_inicial, fecha_final, unidad)", "Diferencia en años (\"Y\"), meses (\"M\") o días (\"D\").", a =>
        {
            var s = D(a, 0);
            var e = D(a, 1);
            if (e < s) return CalcError.Num;
            var months = (e.Year - s.Year) * 12 + e.Month - s.Month - (e.Day < s.Day ? 1 : 0);
            return a.Text(2).ToUpperInvariant() switch
            {
                "Y" => (double)(months / 12),
                "M" => (double)months,
                "D" => (e - s).TotalDays,
                "YM" => (double)(months % 12),
                "MD" => (double)(e.Day >= s.Day ? e.Day - s.Day : (e - s.AddMonths(months)).Days),
                "YD" => (e - s.AddYears(months / 12)).TotalDays,
                _ => CalcError.Num,
            };
        });
        yield return F("DATEVALUE", "FECHANUMERO", 1, 1, C, "FECHANUMERO(texto_de_fecha)", "Convierte un texto de fecha en número.", a =>
            InputParser.TryParseDate(a.Text(0), out var d, out _) ? Math.Floor(d) : CalcError.Value);
        yield return F("TIMEVALUE", "HORANUMERO", 1, 1, C, "HORANUMERO(texto_de_hora)", "Convierte un texto de hora en número.", a =>
            InputParser.TryParseDate(a.Text(0), out var d, out _) ? d - Math.Floor(d) : CalcError.Value);
        yield return F("YEARFRAC", "FRAC.AÑO", 2, 3, C, "FRAC.AÑO(fecha_inicial, fecha_final, [base])", "Fracción de año entre dos fechas.", a =>
        {
            var s = D(a, 0);
            var e = D(a, 1);
            if (e < s) (s, e) = (e, s);
            return a.Int(2, 0) switch
            {
                1 => (e - s).TotalDays / (DateTime.IsLeapYear(s.Year) ? 366 : 365),
                2 => (e - s).TotalDays / 360,
                3 => (e - s).TotalDays / 365,
                _ => ((e.Year - s.Year) * 360 + (e.Month - s.Month) * 30 + (Math.Min(e.Day, 30) - Math.Min(s.Day, 30))) / 360.0,
            };
        });
    }

    private static HashSet<DateTime> Holidays(Args a, int i) =>
        a.IsMissing(i) ? new() : a.Range(i).Flatten().OfType<double>().Select(d => Dates.ToDate(Math.Floor(d)).Date).ToHashSet();

    private static bool IsWorkday(DateTime d, HashSet<DateTime> holidays) =>
        d.DayOfWeek is not (DayOfWeek.Saturday or DayOfWeek.Sunday) && !holidays.Contains(d.Date);
}

internal static class FinancialFunctions
{
    private static bool BadPeriods(Args a) => a.Int(3) < 1 || a.Int(4) < a.Int(3) || a.Int(4) > a.Number(1) || a.Number(1) > 100_000;

    public static IEnumerable<FunctionDef> Defs()
    {
        const string C = "Financieras";
        yield return F("PMT", "PAGO", 3, 5, C, "PAGO(tasa, nper, va, [vf], [tipo])", "Pago periódico de un préstamo.", a =>
            Pmt(a.Number(0), a.Number(1), a.Number(2), a.Number(3, 0), a.Int(4, 0)));
        yield return F("PV", "VA", 3, 5, C, "VA(tasa, nper, pago, [vf], [tipo])", "Valor actual de una inversión.", a =>
        {
            double r = a.Number(0), n = a.Number(1), p = a.Number(2), fv = a.Number(3, 0);
            var t = a.Int(4, 0);
            if (r == 0) return -fv - p * n;
            var f = Math.Pow(1 + r, n);
            return (-fv - p * (1 + r * t) * (f - 1) / r) / f;
        });
        yield return F("FV", "VF", 3, 5, C, "VF(tasa, nper, pago, [va], [tipo])", "Valor futuro de una inversión.", a =>
            Fv(a.Number(0), a.Number(1), a.Number(2), a.Number(3, 0), a.Int(4, 0)));
        yield return F("NPER", "NPER", 3, 5, C, "NPER(tasa, pago, va, [vf], [tipo])", "Número de periodos.", a =>
        {
            double r = a.Number(0), p = a.Number(1), pv = a.Number(2), fv = a.Number(3, 0);
            var t = a.Int(4, 0);
            if (r == 0) return p == 0 ? CalcError.Num : -(pv + fv) / p;
            var num = p * (1 + r * t) - fv * r;
            var den = pv * r + p * (1 + r * t);
            if (num / den <= 0) return CalcError.Num;
            return Math.Log(num / den) / Math.Log(1 + r);
        });
        yield return F("RATE", "TASA", 3, 6, C, "TASA(nper, pago, va, [vf], [tipo], [estimar])", "Tasa de interés por periodo.", a =>
        {
            double n = a.Number(0), p = a.Number(1), pv = a.Number(2), fv = a.Number(3, 0);
            var t = a.Int(4, 0);
            var rate = a.Number(5, 0.1);
            for (var i = 0; i < 100; i++)
            {
                var f = FvRaw(rate, n, p, pv, t) + fv;
                var df = (FvRaw(rate + 1e-7, n, p, pv, t) + fv - f) / 1e-7;
                if (df == 0) break;
                var next = rate - f / df;
                if (Math.Abs(next - rate) < 1e-10) return next;
                rate = next;
            }
            return CalcError.Num;
        });
        yield return F("NPV", "VNA", 2, 255, C, "VNA(tasa, valor1, [valor2], …)", "Valor neto actual de flujos.", a =>
        {
            var r = a.Number(0);
            return a.Numbers(1).Select((v, i) => v / Math.Pow(1 + r, i + 1)).Sum();
        });
        yield return F("IRR", "TIR", 1, 2, C, "TIR(valores, [estimar])", "Tasa interna de retorno.", a => Irr(a.Numbers(0, 1).ToList(), a.Number(1, 0.1)));
        yield return F("MIRR", "TIRM", 3, 3, C, "TIRM(valores, tasa_financiamiento, tasa_reinversión)", "TIR modificada.", a =>
        {
            var values = a.Numbers(0, 1).ToList();
            double fr = a.Number(1), rr = a.Number(2);
            var n = values.Count;
            var pvNeg = values.Select((v, i) => v < 0 ? v / Math.Pow(1 + fr, i) : 0).Sum();
            var fvPos = values.Select((v, i) => v > 0 ? v * Math.Pow(1 + rr, n - i - 1) : 0).Sum();
            return pvNeg == 0 || fvPos == 0 ? CalcError.Div0 : Math.Pow(-fvPos / pvNeg, 1.0 / (n - 1)) - 1;
        });
        yield return F("IPMT", "PAGOINT", 4, 6, C, "PAGOINT(tasa, periodo, nper, va, [vf], [tipo])", "Interés de un periodo.", a =>
            Ipmt(a.Number(0), a.Number(1), a.Number(2), a.Number(3), a.Number(4, 0), a.Int(5, 0)));
        yield return F("PPMT", "PAGOPRIN", 4, 6, C, "PAGOPRIN(tasa, periodo, nper, va, [vf], [tipo])", "Capital pagado en un periodo.", a =>
        {
            var pmt = Pmt(a.Number(0), a.Number(2), a.Number(3), a.Number(4, 0), a.Int(5, 0));
            var ipmt = Ipmt(a.Number(0), a.Number(1), a.Number(2), a.Number(3), a.Number(4, 0), a.Int(5, 0));
            return pmt is double p && ipmt is double i ? p - i : CalcError.Num;
        });
        yield return F("CUMIPMT", "PAGO.INT.ENTRE", 6, 6, C, "PAGO.INT.ENTRE(tasa, nper, va, periodo_inicial, periodo_final, tipo)", "Interés acumulado entre dos periodos.", a =>
        {
            double total = 0;
            if (BadPeriods(a)) return CalcError.Num;
            for (var per = a.Int(3); per <= a.Int(4); per++)
                total += Ipmt(a.Number(0), per, a.Number(1), a.Number(2), 0, a.Int(5)) is double d ? d : 0;
            return total;
        });
        yield return F("CUMPRINC", "PAGO.PRINC.ENTRE", 6, 6, C, "PAGO.PRINC.ENTRE(tasa, nper, va, periodo_inicial, periodo_final, tipo)", "Capital acumulado entre dos periodos.", a =>
        {
            var pmt = Pmt(a.Number(0), a.Number(1), a.Number(2), 0, a.Int(5)) is double p ? p : 0;
            double total = 0;
            if (BadPeriods(a)) return CalcError.Num;
            for (var per = a.Int(3); per <= a.Int(4); per++)
                total += pmt - (Ipmt(a.Number(0), per, a.Number(1), a.Number(2), 0, a.Int(5)) is double d ? d : 0);
            return total;
        });
        yield return F("SLN", "SLN", 3, 3, C, "SLN(costo, valor_residual, vida)", "Depreciación lineal.", a =>
            a.Number(2) == 0 ? CalcError.Div0 : (a.Number(0) - a.Number(1)) / a.Number(2));
        yield return F("SYD", "SYD", 4, 4, C, "SYD(costo, valor_residual, vida, periodo)", "Depreciación por suma de dígitos.", a =>
        {
            double c = a.Number(0), s = a.Number(1), l = a.Number(2), p = a.Number(3);
            return (c - s) * (l - p + 1) * 2 / (l * (l + 1));
        });
        yield return F("DDB", "DDB", 4, 5, C, "DDB(costo, valor_residual, vida, periodo, [factor])", "Depreciación por doble disminución.", a =>
        {
            double c = a.Number(0), s = a.Number(1), l = a.Number(2), p = a.Number(3), f = a.Number(4, 2);
            double book = c, dep = 0;
            for (var i = 1; i <= p; i++)
            {
                dep = Math.Min(book * f / l, Math.Max(0, book - s));
                book -= dep;
            }
            return dep;
        });
        yield return F("DB", "DB", 4, 5, C, "DB(costo, valor_residual, vida, periodo, [mes])", "Depreciación de saldo fijo.", a =>
        {
            double c = a.Number(0), s = a.Number(1), l = a.Number(2), p = a.Number(3), m = a.Number(4, 12);
            if (c <= 0) return 0d;
            var rate = Math.Round(1 - Math.Pow(s / c, 1 / l), 3);
            var total = 0d;
            var dep = c * rate * m / 12;
            if (p == 1) return dep;
            total = dep;
            for (var i = 2; i <= p; i++)
            {
                dep = i == l + 1 ? (c - total) * rate * (12 - m) / 12 : (c - total) * rate;
                total += dep;
            }
            return dep;
        });
        yield return F("XNPV", "VNA.NO.PER", 3, 3, C, "VNA.NO.PER(tasa, valores, fechas)", "Valor actual con fechas irregulares.", a =>
        {
            var r = a.Number(0);
            var v = a.Numbers(1, 2).ToList();
            var d = a.Numbers(2, 3).ToList();
            if (v.Count != d.Count) return CalcError.Num;
            return v.Select((x, i) => x / Math.Pow(1 + r, (d[i] - d[0]) / 365)).Sum();
        });
        yield return F("XIRR", "TIR.NO.PER", 2, 3, C, "TIR.NO.PER(valores, fechas, [estimar])", "TIR con fechas irregulares.", a =>
        {
            var v = a.Numbers(0, 1).ToList();
            var d = a.Numbers(1, 2).ToList();
            if (v.Count != d.Count || v.Count < 2) return CalcError.Num;
            var r = a.Number(2, 0.1);
            for (var i = 0; i < 100; i++)
            {
                double f = 0, df = 0;
                for (var k = 0; k < v.Count; k++)
                {
                    var t = (d[k] - d[0]) / 365;
                    f += v[k] / Math.Pow(1 + r, t);
                    df -= t * v[k] / Math.Pow(1 + r, t + 1);
                }
                if (df == 0) break;
                var next = r - f / df;
                if (Math.Abs(next - r) < 1e-10) return next;
                r = next;
            }
            return CalcError.Num;
        });
        yield return F("EFFECT", "INT.EFECTIVO", 2, 2, C, "INT.EFECTIVO(int_nominal, núm_per_año)", "Tasa efectiva anual.", a =>
        {
            var n = Math.Floor(a.Number(1));
            return n < 1 ? CalcError.Num : Math.Pow(1 + a.Number(0) / n, n) - 1;
        });
        yield return F("NOMINAL", "TASA.NOMINAL", 2, 2, C, "TASA.NOMINAL(tasa_efectiva, núm_per_año)", "Tasa nominal anual.", a =>
        {
            var n = Math.Floor(a.Number(1));
            return n < 1 ? CalcError.Num : n * (Math.Pow(1 + a.Number(0), 1 / n) - 1);
        });
    }

    private static object Pmt(double r, double n, double pv, double fv, int t)
    {
        if (n == 0) return CalcError.Num;
        if (r == 0) return -(pv + fv) / n;
        var f = Math.Pow(1 + r, n);
        return -(r * (pv * f + fv)) / ((1 + r * t) * (f - 1));
    }

    private static double FvRaw(double r, double n, double p, double pv, int t)
    {
        if (r == 0) return -(pv + p * n);
        var f = Math.Pow(1 + r, n);
        return -(pv * f + p * (1 + r * t) * (f - 1) / r);
    }

    private static object Fv(double r, double n, double p, double pv, int t) => FvRaw(r, n, p, pv, t);

    private static object Ipmt(double r, double per, double n, double pv, double fv, int t)
    {
        if (per < 1 || per > n) return CalcError.Num;
        if (Pmt(r, n, pv, fv, t) is not double pmt) return CalcError.Num;
        if (t == 1 && per == 1) return 0d;
        var balance = FvRaw(r, per - 1, pmt, pv, t);
        var interest = balance * r;
        return t == 1 ? interest / (1 + r) : interest;
    }

    private static object Irr(List<double> values, double guess)
    {
        if (!values.Any(v => v < 0) || !values.Any(v => v > 0)) return CalcError.Num;
        var r = guess;
        for (var i = 0; i < 200; i++)
        {
            double f = 0, df = 0;
            for (var k = 0; k < values.Count; k++)
            {
                f += values[k] / Math.Pow(1 + r, k);
                df -= k * values[k] / Math.Pow(1 + r, k + 1);
            }
            if (df == 0) break;
            var next = r - f / df;
            if (Math.Abs(next - r) < 1e-12) return next;
            r = next;
        }
        return CalcError.Num;
    }
}

internal static class InfoFunctions
{
    private static object? Plain(Args a, int i)
    {
        var v = a.Raw(i);
        return v is RangeValue r ? Evaluator.Intersect(r, a.Context) : v;
    }

    public static IEnumerable<FunctionDef> Defs()
    {
        const string C = "Información";
        yield return F("ISBLANK", "ESBLANCO", 1, 1, C, "ESBLANCO(valor)", "VERDADERO si la celda está vacía.", a => Plain(a, 0) is null);
        yield return F("ISNUMBER", "ESNUMERO", 1, 1, C, "ESNUMERO(valor)", "VERDADERO si es un número.", a => Plain(a, 0) is double);
        yield return F("ISTEXT", "ESTEXTO", 1, 1, C, "ESTEXTO(valor)", "VERDADERO si es texto.", a => Plain(a, 0) is string);
        yield return F("ISNONTEXT", "ESNOTEXTO", 1, 1, C, "ESNOTEXTO(valor)", "VERDADERO si no es texto.", a => Plain(a, 0) is not string);
        yield return F("ISERROR", "ESERROR", 1, 1, C, "ESERROR(valor)", "VERDADERO si es cualquier error.", a => Plain(a, 0) is CalcError);
        yield return F("ISERR", "ESERR", 1, 1, C, "ESERR(valor)", "VERDADERO si es un error distinto de #N/D.", a => Plain(a, 0) is CalcError { Type: not ErrorType.NA });
        yield return F("ISNA", "ESNOD", 1, 1, C, "ESNOD(valor)", "VERDADERO si es #N/D.", a => Plain(a, 0) is CalcError { Type: ErrorType.NA });
        yield return F("ISLOGICAL", "ESLOGICO", 1, 1, C, "ESLOGICO(valor)", "VERDADERO si es un valor lógico.", a => Plain(a, 0) is bool);
        yield return F("ISEVEN", "ES.PAR", 1, 1, C, "ES.PAR(número)", "VERDADERO si es par.", a => Math.Floor(Math.Abs(a.Number(0))) % 2 == 0);
        yield return F("ISODD", "ES.IMPAR", 1, 1, C, "ES.IMPAR(número)", "VERDADERO si es impar.", a => Math.Floor(Math.Abs(a.Number(0))) % 2 == 1);
        yield return F("ISFORMULA", "ESFORMULA", 1, 1, C, "ESFORMULA(referencia)", "VERDADERO si la celda contiene una fórmula.", a =>
            a.Node(0) is RefNode r && a.Context.SheetFor(r.Sheet).Get(r.Cell)?.HasFormula == true);
        yield return F("NA", "NOD", 0, 0, C, "NOD()", "Devuelve el error #N/D.", _ => CalcError.NA);
        yield return F("TYPE", "TIPO", 1, 1, C, "TIPO(valor)", "1 número, 2 texto, 4 lógico, 16 error, 64 matriz.", a => a.Raw(0) switch
        {
            RangeValue { Rows: > 1 } or RangeValue { Cols: > 1 } => 64d,
            var v => (Plain(a, 0) ?? v) switch { double => 1d, null => 1d, string => 2d, bool => 4d, CalcError => 16d, _ => 1d },
        });
        yield return F("N", "N", 1, 1, C, "N(valor)", "Convierte a número (texto → 0).", a => Plain(a, 0) switch
        {
            double d => d, bool b => b ? 1d : 0d, CalcError e => e, _ => 0d,
        });
        yield return F("ERROR.TYPE", "TIPO.DE.ERROR", 1, 1, C, "TIPO.DE.ERROR(valor_de_error)", "Número que identifica el tipo de error.", a => Plain(a, 0) switch
        {
            CalcError { Type: ErrorType.Null } => 1d,
            CalcError { Type: ErrorType.Div0 } => 2d,
            CalcError { Type: ErrorType.Value } => 3d,
            CalcError { Type: ErrorType.Ref } => 4d,
            CalcError { Type: ErrorType.Name } => 5d,
            CalcError { Type: ErrorType.Num } => 6d,
            CalcError { Type: ErrorType.NA } => 7d,
            _ => CalcError.NA,
        });
    }
}
