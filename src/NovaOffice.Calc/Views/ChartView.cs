using System.Globalization;
using System.Windows;
using System.Windows.Media;
using NovaOffice.Calc.Engine;
using NovaOffice.Calc.Engine.IO;

namespace NovaOffice.Calc.Views;

/// <summary>Dibuja un gráfico a partir de su rango de datos (se actualiza al cambiar las celdas).</summary>
public sealed class ChartView : FrameworkElement
{
    public static readonly Color[] Palette =
    {
        Color.FromRgb(0x44, 0x72, 0xC4), Color.FromRgb(0xED, 0x7D, 0x31), Color.FromRgb(0xA5, 0xA5, 0xA5), Color.FromRgb(0xFF, 0xC0, 0x00),
        Color.FromRgb(0x5B, 0x9B, 0xD5), Color.FromRgb(0x70, 0xAD, 0x47), Color.FromRgb(0x26, 0x44, 0x78), Color.FromRgb(0x9E, 0x48, 0x0E),
    };

    public ChartModel? Model { get; set; }
    public Worksheet? Sheet { get; set; }

    protected override void OnRender(DrawingContext dc)
    {
        var size = new Rect(RenderSize);
        dc.DrawRectangle(Brushes.White, new Pen(new SolidColorBrush(Color.FromRgb(0xD0, 0xD4, 0xDA)), 1), size);
        if (Model is null || Sheet is null || size.Width < 60 || size.Height < 50) return;
        var ppd = VisualTreeHelper.GetDpi(this).PixelsPerDip;
        ChartData data;
        try { data = ChartData.Extract(Sheet, Model.Data); }
        catch (ArgumentException) { return; }

        var top = 8.0;
        if (Model.Title.Length > 0)
        {
            var title = Text(Model.Title, 15, ppd, bold: true);
            dc.DrawText(title, new Point((size.Width - title.Width) / 2, top));
            top += title.Height + 6;
        }

        var bottom = size.Height - 8;
        if (Model.ShowLegend && data.Series.Count > 0)
        {
            var names = Model.Kind == ChartKind.Pie ? data.Categories : data.Series.Select(s => s.Name).ToList();
            bottom -= DrawLegend(dc, names, size, ppd) + 6;
        }

        var plot = new Rect(new Point(10, top), new Point(size.Width - 12, Math.Max(top + 20, bottom)));
        if (data.Series.Count == 0 || data.Categories.Count == 0)
        {
            var empty = Text("Seleccione un rango con números para el gráfico.", 12, ppd);
            dc.DrawText(empty, new Point((size.Width - empty.Width) / 2, plot.Top + plot.Height / 2));
            return;
        }

        switch (Model.Kind)
        {
            case ChartKind.Pie: DrawPie(dc, data, plot, ppd); break;
            case ChartKind.Scatter: DrawXY(dc, data, plot, ppd); break;
            default: DrawCategory(dc, data, plot, ppd); break;
        }
    }

    private double DrawLegend(DrawingContext dc, IReadOnlyList<string> names, Rect size, double ppd)
    {
        var items = names.Take(12).Select((n, i) => (Text: Text(n, 11, ppd), Color: Palette[i % Palette.Length])).ToList();
        // Si no cabe en una línea se reparte en varias, sin salirse del gráfico.
        const double rowHeight = 17;
        var rows = new List<List<(FormattedText Text, Color Color)>> { new() };
        var used = 0.0;
        foreach (var item in items)
        {
            item.Text.MaxTextWidth = Math.Max(20, size.Width - 40);
            item.Text.MaxLineCount = 1;
            item.Text.Trimming = TextTrimming.CharacterEllipsis;
            var width = item.Text.Width + 26;
            if (used > 0 && used + width > size.Width - 16)
            {
                rows.Add(new());
                used = 0;
            }
            rows[^1].Add(item);
            used += width;
        }
        var y = size.Height - 5 - rows.Count * rowHeight;
        foreach (var row in rows)
        {
            var x = Math.Max(8, (size.Width - row.Sum(i => i.Text.Width + 26) + 12) / 2);
            foreach (var (text, color) in row)
            {
                dc.DrawRectangle(new SolidColorBrush(color), null, new Rect(x, y + 3, 10, 10));
                dc.DrawText(text, new Point(x + 14, y));
                x += text.Width + 26;
            }
            y += rowHeight;
        }
        return rows.Count * rowHeight;
    }

    private void DrawCategory(DrawingContext dc, ChartData data, Rect plot, double ppd)
    {
        var values = data.Series.SelectMany(s => s.Values).OfType<double>().ToList();
        if (values.Count == 0) return;
        var (min, max, step) = NiceScale(Math.Min(0, values.Min()), Math.Max(0, values.Max()));
        var horizontal = Model!.Kind == ChartKind.Bar;

        // Margen para etiquetas de ejes.
        var labelWidth = Enumerable.Range(0, (int)Math.Round((max - min) / step) + 1).Max(i => Text(Fmt(min + i * step), 10, ppd).Width) + 8;
        var catLabelHeight = 18.0;
        var area = horizontal
            ? new Rect(new Point(plot.Left + Math.Min(120, data.Categories.Max(c => Text(c, 10, ppd).Width) + 8), plot.Top), new Point(plot.Right, plot.Bottom - catLabelHeight))
            : new Rect(new Point(plot.Left + labelWidth, plot.Top), new Point(plot.Right, plot.Bottom - catLabelHeight));
        if (area.Width <= 10 || area.Height <= 10) return;

        var gridPen = new Pen(new SolidColorBrush(Color.FromRgb(0xE3, 0xE5, 0xE8)), 1);
        var axisPen = new Pen(new SolidColorBrush(Color.FromRgb(0xA0, 0xA4, 0xAA)), 1);
        double ValuePos(double v) => horizontal
            ? area.Left + (v - min) / (max - min) * area.Width
            : area.Bottom - (v - min) / (max - min) * area.Height;

        for (var v = min; v <= max + step / 2; v += step)
        {
            var label = Text(Fmt(v), 10, ppd);
            if (horizontal)
            {
                var x = ValuePos(v);
                dc.DrawLine(gridPen, new Point(x, area.Top), new Point(x, area.Bottom));
                dc.DrawText(label, new Point(x - label.Width / 2, area.Bottom + 3));
            }
            else
            {
                var y = ValuePos(v);
                dc.DrawLine(gridPen, new Point(area.Left, y), new Point(area.Right, y));
                dc.DrawText(label, new Point(area.Left - label.Width - 6, y - label.Height / 2));
            }
        }

        var n = data.Categories.Count;
        var band = (horizontal ? area.Height : area.Width) / n;
        var zero = ValuePos(Math.Clamp(0, min, max));
        for (var i = 0; i < n; i++)
        {
            var label = Text(data.Categories[i], 10, ppd);
            if (horizontal) dc.DrawText(label, new Point(area.Left - label.Width - 6, area.Top + band * (i + 0.5) - label.Height / 2));
            else if (label.Width < band * 1.6 || i % Math.Max(1, (int)Math.Ceiling(label.Width / band)) == 0)
                dc.DrawText(label, new Point(area.Left + band * (i + 0.5) - label.Width / 2, area.Bottom + 3));
        }

        if (Model.Kind is ChartKind.Column or ChartKind.Bar)
        {
            var groupWidth = band * 0.7;
            var barWidth = groupWidth / data.Series.Count;
            for (var s = 0; s < data.Series.Count; s++)
            {
                var brush = new SolidColorBrush(Palette[s % Palette.Length]);
                for (var i = 0; i < n; i++)
                {
                    if (data.Series[s].Values[i] is not double v) continue;
                    var start = band * i + (band - groupWidth) / 2 + barWidth * s;
                    var p = ValuePos(v);
                    var rect = horizontal
                        ? new Rect(new Point(Math.Min(p, zero), area.Top + start), new Point(Math.Max(p, zero), area.Top + start + barWidth * 0.92))
                        : new Rect(new Point(area.Left + start, Math.Min(p, zero)), new Point(area.Left + start + barWidth * 0.92, Math.Max(p, zero)));
                    dc.DrawRectangle(brush, null, rect);
                }
            }
        }
        else
        {
            for (var s = data.Series.Count - 1; s >= 0; s--)
            {
                var color = Palette[s % Palette.Length];
                var points = new List<Point>();
                for (var i = 0; i < n; i++)
                    if (data.Series[s].Values[i] is double v) points.Add(new Point(area.Left + band * (i + 0.5), ValuePos(v)));
                if (points.Count == 0) continue;
                var geometry = new StreamGeometry();
                using (var ctx = geometry.Open())
                {
                    if (Model.Kind == ChartKind.Area)
                    {
                        ctx.BeginFigure(new Point(points[0].X, zero), true, true);
                        foreach (var p in points) ctx.LineTo(p, true, true);
                        ctx.LineTo(new Point(points[^1].X, zero), true, true);
                    }
                    else
                    {
                        ctx.BeginFigure(points[0], false, false);
                        foreach (var p in points.Skip(1)) ctx.LineTo(p, true, true);
                    }
                }
                if (Model.Kind == ChartKind.Area) dc.DrawGeometry(new SolidColorBrush(Color.FromArgb(0xB0, color.R, color.G, color.B)), new Pen(new SolidColorBrush(color), 1.5), geometry);
                else
                {
                    dc.DrawGeometry(null, new Pen(new SolidColorBrush(color), 2.25) { LineJoin = PenLineJoin.Round }, geometry);
                    foreach (var p in points) dc.DrawEllipse(Brushes.White, new Pen(new SolidColorBrush(color), 2), p, 3.5, 3.5);
                }
            }
        }
        dc.DrawLine(axisPen, horizontal ? new Point(zero, area.Top) : new Point(area.Left, zero), horizontal ? new Point(zero, area.Bottom) : new Point(area.Right, zero));
    }

    private void DrawXY(DrawingContext dc, ChartData data, Rect plot, double ppd)
    {
        var xs = data.Categories.Select(c => double.TryParse(c.Replace(",", ""), NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? d : (double?)null).ToList();
        var ys = data.Series.SelectMany(s => s.Values).OfType<double>().ToList();
        var xv = xs.OfType<double>().ToList();
        if (xv.Count == 0 || ys.Count == 0) return;
        var (xmin, xmax, xstep) = NiceScale(xv.Min(), xv.Max());
        var (ymin, ymax, ystep) = NiceScale(Math.Min(0, ys.Min()), ys.Max());
        var area = new Rect(new Point(plot.Left + 44, plot.Top), new Point(plot.Right, plot.Bottom - 18));
        var gridPen = new Pen(new SolidColorBrush(Color.FromRgb(0xE3, 0xE5, 0xE8)), 1);
        double X(double v) => area.Left + (v - xmin) / (xmax - xmin) * area.Width;
        double Y(double v) => area.Bottom - (v - ymin) / (ymax - ymin) * area.Height;
        for (var v = ymin; v <= ymax + ystep / 2; v += ystep)
        {
            dc.DrawLine(gridPen, new Point(area.Left, Y(v)), new Point(area.Right, Y(v)));
            var t = Text(Fmt(v), 10, ppd);
            dc.DrawText(t, new Point(area.Left - t.Width - 6, Y(v) - t.Height / 2));
        }
        for (var v = xmin; v <= xmax + xstep / 2; v += xstep)
        {
            var t = Text(Fmt(v), 10, ppd);
            dc.DrawText(t, new Point(X(v) - t.Width / 2, area.Bottom + 3));
        }
        for (var s = 0; s < data.Series.Count; s++)
        {
            var color = new SolidColorBrush(Palette[s % Palette.Length]);
            for (var i = 0; i < xs.Count; i++)
                if (xs[i] is double x && data.Series[s].Values[i] is double y)
                    dc.DrawEllipse(color, null, new Point(X(x), Y(y)), 4, 4);
        }
    }

    private void DrawPie(DrawingContext dc, ChartData data, Rect plot, double ppd)
    {
        var values = data.Series[0].Values.Select(v => Math.Max(0, v ?? 0)).ToList();
        var total = values.Sum();
        if (total <= 0) return;
        var radius = Math.Min(plot.Width, plot.Height) / 2 - 4;
        var center = new Point(plot.Left + plot.Width / 2, plot.Top + plot.Height / 2);
        var angle = -Math.PI / 2;
        for (var i = 0; i < values.Count; i++)
        {
            var sweep = values[i] / total * 2 * Math.PI;
            if (sweep <= 0) continue;
            var start = new Point(center.X + radius * Math.Cos(angle), center.Y + radius * Math.Sin(angle));
            var end = new Point(center.X + radius * Math.Cos(angle + sweep), center.Y + radius * Math.Sin(angle + sweep));
            var g = new StreamGeometry();
            using (var ctx = g.Open())
            {
                ctx.BeginFigure(center, true, true);
                ctx.LineTo(start, true, true);
                ctx.ArcTo(end, new Size(radius, radius), 0, sweep > Math.PI, SweepDirection.Clockwise, true, true);
            }
            dc.DrawGeometry(new SolidColorBrush(Palette[i % Palette.Length]), new Pen(Brushes.White, 1.5), g);
            var mid = angle + sweep / 2;
            var label = Text($"{values[i] / total:0%}", 11, ppd, bold: true, color: Brushes.White);
            if (sweep > 0.25)
                dc.DrawText(label, new Point(center.X + radius * 0.62 * Math.Cos(mid) - label.Width / 2, center.Y + radius * 0.62 * Math.Sin(mid) - label.Height / 2));
            angle += sweep;
        }
    }

    private static (double Min, double Max, double Step) NiceScale(double min, double max)
    {
        if (Math.Abs(max - min) < 1e-12) { max = min + 1; }
        var range = max - min;
        var rough = range / 5;
        var magnitude = Math.Pow(10, Math.Floor(Math.Log10(rough)));
        var residual = rough / magnitude;
        var step = (residual > 5 ? 10 : residual > 2 ? 5 : residual > 1 ? 2 : 1) * magnitude;
        return (Math.Floor(min / step) * step, Math.Ceiling(max / step) * step, step);
    }

    private static string Fmt(double v) => Math.Abs(v) >= 1000 ? v.ToString("#,##0", CultureInfo.InvariantCulture) : v.ToString("0.##", CultureInfo.InvariantCulture);

    private static FormattedText Text(string text, double size, double ppd, bool bold = false, Brush? color = null) =>
        new(text, CultureInfo.CurrentCulture, FlowDirection.LeftToRight,
            new Typeface(new FontFamily("Segoe UI"), FontStyles.Normal, bold ? FontWeights.SemiBold : FontWeights.Normal, FontStretches.Normal),
            size, color ?? new SolidColorBrush(Color.FromRgb(0x40, 0x44, 0x4C)), ppd);
}
