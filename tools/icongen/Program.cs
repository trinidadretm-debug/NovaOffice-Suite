using System.IO;
using System.Globalization;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;

// Genera los iconos de NovaOffice (aplicación y tipos de documento) como .ico multi-tamaño y .png de vista previa.
var outDir = args.Length > 0 ? args[0] : ".";
Directory.CreateDirectory(outDir);
int[] sizes = { 16, 20, 24, 32, 40, 48, 64, 96, 128, 256 };

var t = new Thread(() =>
{
    Ico("NovaOffice", AppIcon);
    Ico("NovaWriter", (dc, px) => DocIcon(dc, px, "#2B579A", "W"));
    Ico("NovaCalc", (dc, px) => DocIcon(dc, px, "#217346", "C"));
    Ico("NovaSlides", (dc, px) => DocIcon(dc, px, "#C43E1C", "S"));
    Ico("NovaPdf", (dc, px) => DocIcon(dc, px, "#B4123A", "PDF"));
});
t.SetApartmentState(ApartmentState.STA);
t.Start();
t.Join();
Console.WriteLine("ok");

void Ico(string name, Action<DrawingContext, int> draw)
{
    var frames = sizes.Select(s => (s, data: s >= 64 ? Png(Render(s, draw)) : Dib(Render(s, draw)))).ToList();
    using (var fs = File.Create(Path.Combine(outDir, name + ".ico")))
    {
        var w = new BinaryWriter(fs);
        w.Write((short)0); w.Write((short)1); w.Write((short)frames.Count);
        var offset = 6 + 16 * frames.Count;
        foreach (var (s, data) in frames)
        {
            w.Write((byte)(s >= 256 ? 0 : s)); w.Write((byte)(s >= 256 ? 0 : s)); w.Write((byte)0); w.Write((byte)0);
            w.Write((short)1); w.Write((short)32); w.Write(data.Length); w.Write(offset);
            offset += data.Length;
        }
        foreach (var (_, data) in frames) w.Write(data);
    }
    foreach (var s in new[] { 256, 48, 32, 16 })
        File.WriteAllBytes(Path.Combine(outDir, $"{name}-{s}.png"), Png(Render(s, draw)));
}

static Color C(string hex) => (Color)ColorConverter.ConvertFromString(hex);

// Estrella "nova" de cuatro puntas con lados cóncavos.
static Geometry Star(Point c, double r, double inner)
{
    var g = new StreamGeometry();
    using (var ctx = g.Open())
    {
        Point P(double ang, double rad) => new(c.X + rad * Math.Cos(ang), c.Y + rad * Math.Sin(ang));
        ctx.BeginFigure(new Point(c.X, c.Y - r), true, true);
        for (var i = 0; i < 4; i++)
        {
            var a = -Math.PI / 2 + i * Math.PI / 2;
            ctx.QuadraticBezierTo(P(a + Math.PI / 4, inner), P(a + Math.PI / 2, r), true, true);
        }
    }
    g.Freeze();
    return g;
}

static Geometry Moved(Geometry g, double dx, double dy)
{
    var c = g.Clone();
    c.Transform = new TranslateTransform(dx, dy);
    return c;
}

static void AppIcon(DrawingContext dc, int px)
{
    var small = px <= 24;
    var m = small ? 6.0 : 14.0;
    var rect = new Rect(m, m, 256 - 2 * m, 256 - 2 * m);
    var radius = small ? 44.0 : 56.0;
    var bg = new LinearGradientBrush(new GradientStopCollection
    {
        new(C("#7C83FF"), 0), new(C("#4F46E5"), 0.55), new(C("#3730A3"), 1),
    }, new Point(0, 0), new Point(1, 1));
    if (!small)
        dc.DrawRoundedRectangle(new SolidColorBrush(Color.FromArgb(60, 20, 16, 80)), null, new Rect(rect.X, rect.Y + 6, rect.Width, rect.Height - 2), radius, radius);
    dc.DrawRoundedRectangle(bg, null, rect, radius, radius);
    if (!small)
    {
        // Brillo superior
        var gloss = new LinearGradientBrush(Color.FromArgb(70, 255, 255, 255), Color.FromArgb(0, 255, 255, 255), 90);
        dc.PushClip(new RectangleGeometry(rect, radius, radius));
        dc.DrawEllipse(gloss, null, new Point(128, -20), 190, 130);
        dc.Pop();
        // Franja de los módulos: NovaWriter, NovaCalc, NovaSlides, NovaPDF
        var cols = new[] { "#3B82F6", "#22A06B", "#F0602C", "#E11D48" };
        var stripY = rect.Bottom - 30;
        const double w = 30, gap = 8;
        var x0 = 128 - (4 * w + 3 * gap) / 2;
        for (var i = 0; i < 4; i++)
            dc.DrawRoundedRectangle(new SolidColorBrush(C(cols[i])), new Pen(new SolidColorBrush(Color.FromArgb(90, 255, 255, 255)), 1.5),
                new Rect(x0 + i * (w + gap), stripY, w, 9), 4.5, 4.5);
    }
    // "N" blanca cuya pata derecha termina en una estrella
    double top = small ? 64 : 70, bottom = small ? 196 : 180;
    double l = small ? 62 : 72, sw = small ? 38 : 30, r = small ? 194 : 184;
    var diag = small ? 52.0 : 50.0;
    var starStemTop = top + (small ? 18 : 34);
    var n = new StreamGeometry();
    using (var ctx = n.Open())
    {
        ctx.BeginFigure(new Point(l, bottom), true, true);
        ctx.LineTo(new Point(l, top), true, true);
        ctx.LineTo(new Point(l + sw, top), true, true);
        ctx.LineTo(new Point(r - sw, bottom - diag), true, true);
        ctx.LineTo(new Point(r - sw, starStemTop), true, true);
        ctx.LineTo(new Point(r, starStemTop), true, true);
        ctx.LineTo(new Point(r, bottom), true, true);
        ctx.LineTo(new Point(r - sw, bottom), true, true);
        ctx.LineTo(new Point(l + sw, top + diag), true, true);
        ctx.LineTo(new Point(l + sw, bottom), true, true);
    }
    n.Freeze();
    if (!small) dc.DrawGeometry(new SolidColorBrush(Color.FromArgb(55, 20, 10, 90)), null, Moved(n, 0, 4));
    dc.DrawGeometry(Brushes.White, null, n);
    var sc = new Point(r - sw / 2, top + (small ? 2 : 6));
    if (!small)
        dc.DrawEllipse(new RadialGradientBrush(Color.FromArgb(150, 255, 236, 170), Color.FromArgb(0, 255, 236, 170)), null, sc, 46, 46);
    var starBrush = new RadialGradientBrush(C("#FFFFFF"), C("#FCD34D"));
    dc.DrawGeometry(starBrush, small ? null : new Pen(new SolidColorBrush(C("#F59E0B")), 1.2), Star(sc, 34, small ? 9 : 8));
}

static void DocIcon(DrawingContext dc, int px, string accentHex, string label)
{
    var small = px <= 24;
    var accent = C(accentHex);
    double l = small ? 36 : 44, t = small ? 10 : 14, rgt = small ? 220 : 212, b = small ? 246 : 242, fold = small ? 56 : 60;
    var line = new SolidColorBrush(C("#C7C9D9"));
    var page = new StreamGeometry();
    using (var ctx = page.Open())
    {
        ctx.BeginFigure(new Point(l, t), true, true);
        ctx.LineTo(new Point(rgt - fold, t), true, true);
        ctx.LineTo(new Point(rgt, t + fold), true, true);
        ctx.LineTo(new Point(rgt, b), true, true);
        ctx.LineTo(new Point(l, b), true, true);
    }
    page.Freeze();
    if (!small) dc.DrawGeometry(new SolidColorBrush(Color.FromArgb(50, 0, 0, 40)), null, Moved(page, 0, 4));
    dc.DrawGeometry(Brushes.White, new Pen(line, small ? 8 : 3), page);
    var corner = new StreamGeometry();
    using (var ctx = corner.Open())
    {
        ctx.BeginFigure(new Point(rgt - fold, t), true, true);
        ctx.LineTo(new Point(rgt - fold, t + fold), true, true);
        ctx.LineTo(new Point(rgt, t + fold), true, true);
    }
    dc.DrawGeometry(new SolidColorBrush(C("#E4E6F0")), new Pen(line, small ? 6 : 3), corner);
    if (!small)
        for (var i = 0; i < 4; i++)
            dc.DrawRoundedRectangle(new SolidColorBrush(C("#D9DCE8")), null, new Rect(l + 28, t + 86 + i * 22, i == 3 ? 70 : 120, 9), 4.5, 4.5);
    // Placa del color del módulo con su letra
    var plate = small ? new Rect(8, 112, 168, 132) : new Rect(14, 140, 150, 100);
    var radius = small ? 22.0 : 18.0;
    dc.DrawRoundedRectangle(new LinearGradientBrush(Lighter(accent, 0.18), accent, 90), null, plate, radius, radius);
    var tf = new Typeface(new FontFamily("Segoe UI"), FontStyles.Normal, FontWeights.Bold, FontStretches.Normal);
    var size = label.Length > 1 ? (small ? 74 : 56) : (small ? 112 : 80);
    var ft = new FormattedText(label, CultureInfo.InvariantCulture, FlowDirection.LeftToRight, tf, size, Brushes.White, 1.0);
    dc.DrawText(ft, new Point(plate.X + (plate.Width - ft.Width) / 2, plate.Y + (plate.Height - ft.Height) / 2));
    if (!small)
        dc.DrawGeometry(new RadialGradientBrush(C("#FFFFFF"), C("#FCD34D")), new Pen(new SolidColorBrush(C("#F59E0B")), 1), Star(new Point(plate.Right - 4, plate.Top + 4), 24, 6));
}

static Color Lighter(Color c, double f) =>
    Color.FromRgb((byte)(c.R + (255 - c.R) * f), (byte)(c.G + (255 - c.G) * f), (byte)(c.B + (255 - c.B) * f));

static BitmapSource Render(int px, Action<DrawingContext, int> draw)
{
    var v = new DrawingVisual();
    using (var dc = v.RenderOpen())
    {
        dc.PushTransform(new ScaleTransform(px / 256.0, px / 256.0));
        draw(dc, px);
        dc.Pop();
    }
    var bmp = new RenderTargetBitmap(px, px, 96, 96, PixelFormats.Pbgra32);
    bmp.Render(v);
    bmp.Freeze();
    return bmp;
}

static byte[] Png(BitmapSource b)
{
    var e = new PngBitmapEncoder();
    e.Frames.Add(BitmapFrame.Create(b));
    using var ms = new MemoryStream();
    e.Save(ms);
    return ms.ToArray();
}

// BMP de 32 bits (BGRA) + máscara AND, de abajo arriba, como pide el formato ICO para los tamaños pequeños.
static byte[] Dib(BitmapSource src)
{
    var conv = new FormatConvertedBitmap(src, PixelFormats.Bgra32, null, 0);
    int w = conv.PixelWidth, h = conv.PixelHeight, stride = w * 4;
    var px = new byte[h * stride];
    conv.CopyPixels(px, stride, 0);
    using var ms = new MemoryStream();
    var bw = new BinaryWriter(ms);
    bw.Write(40); bw.Write(w); bw.Write(h * 2); bw.Write((short)1); bw.Write((short)32);
    bw.Write(0); bw.Write(0); bw.Write(0); bw.Write(0); bw.Write(0); bw.Write(0);
    for (var y = h - 1; y >= 0; y--) bw.Write(px, y * stride, stride);
    bw.Write(new byte[((w + 31) / 32) * 4 * h]);
    return ms.ToArray();
}
