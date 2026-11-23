using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Windows;
using System.Windows.Documents;
using System.Windows.Media;

namespace NovaOffice.Pdf.Engine.Writing;

public enum PdfQuality { Standard, High, Minimum }

public sealed class PdfBuildOptions
{
    /// <summary>PDF/A-2b: fuentes incrustadas, perfil de color, metadatos XMP; sin cifrado.</summary>
    public bool PdfA { get; init; }
    public PdfQuality Quality { get; init; } = PdfQuality.Standard;
    public string Title { get; init; } = "";
    public string Author { get; init; } = "";
    public string Subject { get; init; } = "";
    public string Keywords { get; init; } = "";
    public string Language { get; init; } = "es-DO";
    public string CreatorTool { get; init; } = "NovaOffice Suite";
}

/// <summary>
/// Construye un PDF a partir de páginas WPF (Visual o DocumentPage ya maquetados). Es lo que
/// usan NovaWriter, NovaCalc y NovaSlides para "Guardar como PDF/PDF-A" y NovaPDF para crear
/// documentos: texto real con fuentes incrustadas, marcadores, vínculos y comentarios.
/// </summary>
public sealed class PdfDocumentBuilder
{
    private const double PtPerDip = 0.75;
    private readonly PdfFileWriter _file = new();
    private readonly SharedResources _shared;
    private readonly List<PageEntry> _pages = new();
    private readonly List<(string Title, int Level, int Page, double Top)> _bookmarks = new();

    private sealed class PageEntry
    {
        public required int Object { get; init; }
        public required Size Size { get; init; }
        public required ContentStream Stream { get; init; }
        public required PageTextIndex Text { get; init; }
        public List<string> Annotations { get; } = new();
    }

    public PdfDocumentBuilder(PdfBuildOptions options)
    {
        Options = options;
        _shared = new SharedResources(_file, options);
    }

    public PdfBuildOptions Options { get; }
    public int PageCount => _pages.Count;

    public void AddPage(DocumentPage page) => AddPage(page.Visual, page.Size);

    /// <summary>Añade una página del tamaño indicado (en DIP, 1/96 de pulgada) con el contenido del visual.</summary>
    public void AddPage(Visual visual, Size size)
    {
        var heightPt = size.Height * PtPerDip;
        var stream = new ContentStream();
        var basis = new Matrix(PtPerDip, 0, 0, -PtPerDip, 0, heightPt);
        stream.Op("q");
        stream.Cm(basis);
        var text = new PageTextIndex();
        new PageRenderer(_shared, stream, basis, text).RenderRoot(visual);
        stream.Op("Q");
        _pages.Add(new PageEntry { Object = _file.Reserve(), Size = size, Stream = stream, Text = text });
    }

    /// <summary>
    /// Texto invisible (modo de representación 3) ajustado al rectángulo: hace buscables y
    /// copiables las páginas que son imágenes (escaneos reconocidos con OCR, exportación PDF/A de NovaPDF).
    /// </summary>
    public void AddInvisibleText(int page, string text, Rect dip)
    {
        if (page < 0 || page >= _pages.Count || string.IsNullOrWhiteSpace(text) || dip.Width <= 0 || dip.Height <= 0) return;
        if (!new Typeface("Arial").TryGetGlyphTypeface(out var face) && !new Typeface("Segoe UI").TryGetGlyphTypeface(out face)) return;
        var font = _shared.Fonts.Get(face);
        if (font is null) return;
        var glyphs = new List<ushort>();
        var natural = 0.0;
        foreach (var ch in text)
        {
            if (!face.CharacterToGlyphMap.TryGetValue(ch, out var g) || g == 0) continue;
            glyphs.Add(g);
            font.Used.Add(g);
            font.Unicode.TryAdd(g, ch.ToString());
            natural += face.AdvanceWidths[g];
        }
        if (glyphs.Count == 0 || natural <= 0) return;
        var entry = _pages[page];
        var size = dip.Height * 0.85;
        var scale = dip.Width / (natural * size) * 100;
        var cs = entry.Stream;
        cs.Fonts[font.Resource] = font.Object;
        var h = entry.Size.Height * PtPerDip;
        var x = dip.Left * PtPerDip;
        var y = h - (dip.Top + dip.Height * 0.82) * PtPerDip;
        cs.Op($"BT 3 Tr /{font.Resource} {PdfSyntax.Num(size * PtPerDip)} Tf {PdfSyntax.Num(scale)} Tz {PdfSyntax.Num(x)} {PdfSyntax.Num(y)} Td <{string.Concat(glyphs.Select(g => g.ToString("X4")))}> Tj ET");
        foreach (var (ch, i) in text.Select((c, i) => (c, i)))
        {
            var w = dip.Width / Math.Max(1, text.Length);
            entry.Text.Add(ch, new Rect(dip.Left + i * w, dip.Top, w, dip.Height));
        }
        entry.Text.Add('\n', Rect.Empty);
    }

    // ───────────────────────────── Localizar texto ─────────────────────────────

    /// <summary>Texto (sin espacios ni signos, en minúsculas) para comparar sin importar cortes de línea.</summary>
    private static string Normalize(string s, List<int>? map = null)
    {
        var sb = new StringBuilder();
        for (var i = 0; i < s.Length; i++)
        {
            var c = s[i];
            if (!char.IsLetterOrDigit(c)) continue;
            sb.Append(char.ToLowerInvariant(c));
            map?.Add(i);
        }
        return sb.ToString();
    }

    /// <summary>
    /// Busca <paramref name="text"/> en la página a partir de la posición <paramref name="after"/>
    /// (índice en el texto de la página). Devuelve los rectángulos (uno por línea) en DIP y la posición final.
    /// </summary>
    public (IReadOnlyList<Rect> Rects, int End)? FindText(int page, string text, int after = 0)
    {
        if (page < 0 || page >= _pages.Count) return null;
        var index = _pages[page].Text;
        var map = new List<int>();
        var hay = Normalize(index.Text.ToString(), map);
        var needle = Normalize(text);
        if (needle.Length == 0) return null;
        var startNorm = map.FindIndex(i => i >= after);
        if (startNorm < 0) return null;
        var found = hay.IndexOf(needle, startNorm, StringComparison.Ordinal);
        if (found < 0) return null;
        var first = map[found];
        var last = map[found + needle.Length - 1];
        var rects = new List<Rect>();
        Rect? line = null;
        for (var i = first; i <= last; i++)
        {
            var box = index.Boxes[i];
            if (box.IsEmpty) continue;
            if (line is { } l && Math.Abs(l.Top - box.Top) < Math.Max(2, l.Height * 0.5)) line = Rect.Union(l, box);
            else
            {
                if (line is { } done) rects.Add(done);
                line = box;
            }
        }
        if (line is { } final) rects.Add(final);
        return rects.Count == 0 ? null : (rects, last + 1);
    }

    /// <summary>Texto plano reconocido en una página (para pruebas y diagnóstico).</summary>
    public string PageText(int page) => _pages[page].Text.Text.ToString();

    // ───────────────────────────── Navegación y anotaciones ─────────────────────────────

    /// <summary>Marcador (nivel 1 = principal) que lleva a <paramref name="topDip"/> de la página.</summary>
    public void AddBookmark(string title, int level, int page, double topDip)
    {
        if (page < 0 || page >= _pages.Count || string.IsNullOrWhiteSpace(title)) return;
        _bookmarks.Add((title.Trim(), Math.Max(1, level), page, topDip));
    }

    private string RectPt(int page, Rect dip)
    {
        var h = _pages[page].Size.Height * PtPerDip;
        return $"[{PdfSyntax.Num(dip.Left * PtPerDip)} {PdfSyntax.Num(h - dip.Bottom * PtPerDip)} {PdfSyntax.Num(dip.Right * PtPerDip)} {PdfSyntax.Num(h - dip.Top * PtPerDip)}]";
    }

    private string Dest(int page, double topDip) =>
        $"[{PdfSyntax.Ref(_pages[page].Object)} /XYZ 0 {PdfSyntax.Num(_pages[page].Size.Height * PtPerDip - Math.Max(0, topDip - 6) * PtPerDip)} null]";

    public void AddUriLink(int page, Rect dip, string uri)
    {
        if (page < 0 || page >= _pages.Count || string.IsNullOrWhiteSpace(uri)) return;
        var trimmed = uri.Trim();
        var escaped = Uri.TryCreate(trimmed, UriKind.Absolute, out var parsed) ? parsed.AbsoluteUri
            : string.Concat(trimmed.Select(c => c is > ' ' and <= '~' ? c.ToString() : Uri.EscapeDataString(c.ToString())));
        var ascii = new string(escaped.Where(c => c is >= ' ' and <= '~').ToArray());
        _pages[page].Annotations.Add($"<</Type /Annot /Subtype /Link /Rect {RectPt(page, dip)} /Border [0 0 0] /F 4 /A <</S /URI /URI {PdfSyntax.Literal(ascii)}>>>>");
    }

    public void AddPageLink(int page, Rect dip, int targetPage, double targetTopDip)
    {
        if (page < 0 || page >= _pages.Count || targetPage < 0 || targetPage >= _pages.Count) return;
        _pages[page].Annotations.Add($"<</Type /Annot /Subtype /Link /Rect {RectPt(page, dip)} /Border [0 0 0] /F 4 /Dest {Dest(targetPage, targetTopDip)}>>");
    }

    /// <summary>Nota adhesiva (comentario) con apariencia propia, válida también en PDF/A.</summary>
    public void AddNote(int page, Point dip, string author, string text)
    {
        if (page < 0 || page >= _pages.Count) return;
        var rect = new Rect(dip.X, Math.Max(0, dip.Y - 2), 18, 18);
        var ap = _file.AddStream(" /Type /XObject /Subtype /Form /BBox [0 0 13.5 13.5]", Encoding.ASCII.GetBytes(NoteIcon));
        _pages[page].Annotations.Add($"<</Type /Annot /Subtype /Text /Rect {RectPt(page, rect)} /Contents {PdfSyntax.Text(text)} /T {PdfSyntax.Text(author)} /Name /Comment /F 28 /C [1 0.84 0.2] /Open false /M {PdfSyntax.Literal(PdfSyntax.Date(DateTimeOffset.Now))} /AP <</N {PdfSyntax.Ref(ap)}>>>>");
    }

    private const string NoteIcon = "1 0.84 0.2 rg 0.45 0.35 0 RG 0.6 w 0.5 2 12.5 11 re B 0.45 0.35 0 rg 3 9 7.5 0.9 re f 3 6.5 7.5 0.9 re f 3 4 5 0.9 re f";

    // ───────────────────────────── Escritura ─────────────────────────────

    public byte[] ToBytes()
    {
        if (_pages.Count == 0) AddPage(new DrawingVisual(), new Size(8.5 * 96, 11 * 96));
        var pagesObj = _file.Reserve();
        _shared.Fonts.WriteAll();
        foreach (var page in _pages)
        {
            var annots = page.Annotations.Select(a => _file.Add(a)).ToList();
            var contents = _file.AddStream("", page.Stream.Bytes());
            var group = page.Stream.UsesTransparency ? " /Group <</S /Transparency /CS /DeviceRGB /I true>>" : "";
            var annotsEntry = annots.Count > 0 ? $" /Annots [{string.Join(' ', annots.Select(PdfSyntax.Ref))}]" : "";
            _file.Set(page.Object, $"<</Type /Page /Parent {PdfSyntax.Ref(pagesObj)} /MediaBox [0 0 {PdfSyntax.Num(page.Size.Width * PtPerDip)} {PdfSyntax.Num(page.Size.Height * PtPerDip)}] /Resources {page.Stream.Resources()} /Contents {PdfSyntax.Ref(contents)}{group}{annotsEntry}>>");
        }
        _file.Set(pagesObj, $"<</Type /Pages /Kids [{string.Join(' ', _pages.Select(p => PdfSyntax.Ref(p.Object)))}] /Count {_pages.Count}>>");

        var now = DateTimeOffset.Now;
        now = new DateTimeOffset(now.Year, now.Month, now.Day, now.Hour, now.Minute, now.Second, now.Offset);
        var producer = "NovaOffice Suite " + (typeof(PdfDocumentBuilder).Assembly.GetName().Version?.ToString(3) ?? "");
        var info = new StringBuilder("<<");
        if (Options.Title.Length > 0) info.Append("/Title ").Append(PdfSyntax.Text(Options.Title)).Append(' ');
        if (Options.Author.Length > 0) info.Append("/Author ").Append(PdfSyntax.Text(Options.Author)).Append(' ');
        if (Options.Subject.Length > 0) info.Append("/Subject ").Append(PdfSyntax.Text(Options.Subject)).Append(' ');
        if (Options.Keywords.Length > 0) info.Append("/Keywords ").Append(PdfSyntax.Text(Options.Keywords)).Append(' ');
        info.Append("/Creator ").Append(PdfSyntax.Text(Options.CreatorTool)).Append(" /Producer ").Append(PdfSyntax.Text(producer));
        info.Append(" /CreationDate ").Append(PdfSyntax.Literal(PdfSyntax.Date(now))).Append(" /ModDate ").Append(PdfSyntax.Literal(PdfSyntax.Date(now))).Append(">>");
        var infoObj = _file.Add(info.ToString());

        var xmp = PdfA.Xmp(Options.Title, Options.Author, Options.Subject, Options.Keywords, producer, Options.CreatorTool, now, Options.PdfA);
        var metadata = _file.AddStream(" /Type /Metadata /Subtype /XML", Encoding.UTF8.GetBytes(xmp), compress: false);

        var catalog = new StringBuilder($"<</Type /Catalog /Pages {PdfSyntax.Ref(pagesObj)} /Metadata {PdfSyntax.Ref(metadata)} /Lang {PdfSyntax.Literal(Options.Language)} /ViewerPreferences <</DisplayDocTitle true>>");
        if (Options.PdfA)
        {
            var icc = _file.AddStream(" /N 3", PdfA.SrgbProfile());
            var intent = _file.Add($"<</Type /OutputIntent /S /GTS_PDFA1 /OutputConditionIdentifier (sRGB IEC61966-2.1) /Info (sRGB IEC61966-2.1) /RegistryName (http://www.color.org) /DestOutputProfile {PdfSyntax.Ref(icc)}>>");
            catalog.Append(" /OutputIntents [").Append(PdfSyntax.Ref(intent)).Append(']');
        }
        if (_bookmarks.Count > 0)
        {
            catalog.Append(" /Outlines ").Append(PdfSyntax.Ref(WriteOutlines())).Append(" /PageMode /UseOutlines");
        }
        catalog.Append(">>");
        var catalogObj = _file.Add(catalog.ToString());

        var id = MD5.HashData(Encoding.UTF8.GetBytes(Options.Title + now.ToString("o", CultureInfo.InvariantCulture) + Guid.NewGuid()));
        return _file.Build(catalogObj, infoObj, id);
    }

    private sealed class OutlineNode
    {
        public string Title = "";
        public int Page;
        public double Top;
        public int Level;
        public int Object;
        public List<OutlineNode> Children { get; } = new();
    }

    private int WriteOutlines()
    {
        var root = new OutlineNode { Level = 0 };
        var stack = new Stack<OutlineNode>();
        stack.Push(root);
        foreach (var (title, level, page, top) in _bookmarks)
        {
            while (stack.Count > 1 && stack.Peek().Level >= level) stack.Pop();
            var node = new OutlineNode { Title = title, Level = level, Page = page, Top = top, Object = _file.Reserve() };
            stack.Peek().Children.Add(node);
            stack.Push(node);
        }
        root.Object = _file.Reserve();
        WriteChildren(root);
        _file.Set(root.Object, $"<</Type /Outlines /First {PdfSyntax.Ref(root.Children[0].Object)} /Last {PdfSyntax.Ref(root.Children[^1].Object)} /Count {Count(root)}>>");
        return root.Object;

        static int Count(OutlineNode n) => n.Children.Count + n.Children.Sum(c => c.Level <= 1 ? Count(c) : 0);

        void WriteChildren(OutlineNode parent)
        {
            for (var i = 0; i < parent.Children.Count; i++)
            {
                var n = parent.Children[i];
                var sb = new StringBuilder($"<</Title {PdfSyntax.Text(n.Title)} /Parent {PdfSyntax.Ref(parent.Object)} /Dest {Dest(n.Page, n.Top)}");
                if (i > 0) sb.Append(" /Prev ").Append(PdfSyntax.Ref(parent.Children[i - 1].Object));
                if (i < parent.Children.Count - 1) sb.Append(" /Next ").Append(PdfSyntax.Ref(parent.Children[i + 1].Object));
                if (n.Children.Count > 0)
                {
                    // Los títulos principales se muestran abiertos; los de nivel inferior, cerrados.
                    var visible = n.Level <= 1 ? n.Children.Count : -n.Children.Count;
                    sb.Append(" /First ").Append(PdfSyntax.Ref(n.Children[0].Object)).Append(" /Last ").Append(PdfSyntax.Ref(n.Children[^1].Object)).Append(" /Count ").Append(visible);
                }
                sb.Append(">>");
                _file.Set(n.Object, sb.ToString());
                WriteChildren(n);
            }
        }
    }
}
