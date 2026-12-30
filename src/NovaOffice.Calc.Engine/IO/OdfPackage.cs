using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace NovaOffice.Calc.Engine.IO;

/// <summary>Espacios de nombres de OpenDocument.</summary>
public static class Odf
{
    private const string Oasis = "urn:oasis:names:tc:opendocument:xmlns:";
    public static readonly XNamespace Office = Oasis + "office:1.0", Style = Oasis + "style:1.0", Text = Oasis + "text:1.0", Table = Oasis + "table:1.0",
        Draw = Oasis + "drawing:1.0", Fo = Oasis + "xsl-fo-compatible:1.0", Svg = Oasis + "svg-compatible:1.0", Number = Oasis + "datastyle:1.0",
        Presentation = Oasis + "presentation:1.0", Xlink = "http://www.w3.org/1999/xlink";

    /// <summary>Medida con unidad («2.5cm», «10pt») en puntos.</summary>
    public static double? Points(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return null;
        text = text.Trim();
        var end = text.Length;
        while (end > 0 && !char.IsDigit(text[end - 1]) && text[end - 1] != '.') end--;
        if (!double.TryParse(text[..end], NumberStyles.Float, CultureInfo.InvariantCulture, out var value) || !double.IsFinite(value) || Math.Abs(value) > 1e6) return null;
        return text[end..].Trim().ToLowerInvariant() switch
        {
            "cm" => value * 72 / 2.54, "mm" => value * 72 / 25.4, "in" or "inch" => value * 72, "pt" => value, "pc" => value * 12, "px" => value * 0.75, _ => null,
        };
    }

    /// <summary>«#rrggbb» en mayúsculas, o null si es transparente o no es un color.</summary>
    public static string? Color(string? value) =>
        value is { Length: 7 } && value[0] == '#' && value.Skip(1).All(Uri.IsHexDigit) ? value.ToUpperInvariant() : null;

    public static int Count(XElement e, XName name, int max) => int.TryParse((string?)e.Attribute(name), NumberStyles.Integer, CultureInfo.InvariantCulture, out var n) ? Math.Clamp(n, 1, max) : 1;

    /// <summary>Texto de un párrafo con sus espacios, tabuladores y saltos.</summary>
    public static string PlainText(XElement paragraph)
    {
        var sb = new StringBuilder();
        foreach (var node in paragraph.Nodes()) Append(node, sb);
        return sb.ToString();
    }

    private static void Append(XNode node, StringBuilder sb)
    {
        if (node is XText t) sb.Append(Collapse(t.Value, sb.Length == 0 || sb[^1] == ' '));
        else if (node is XElement e)
        {
            if (e.Name == Text + "s") sb.Append(' ', Count(e, Text + "c", 1000));
            else if (e.Name == Text + "tab") sb.Append('\t');
            else if (e.Name == Text + "line-break") sb.Append('\n');
            else if (e.Name != Text + "note" && e.Name != Office + "annotation" && e.Name.Namespace != Draw)
                foreach (var child in e.Nodes()) Append(child, sb);
        }
    }

    /// <summary>OpenDocument trata los saltos de línea y espacios repetidos del XML como un solo espacio.</summary>
    public static string Collapse(string text, bool afterSpace)
    {
        var sb = new StringBuilder(text.Length);
        foreach (var c in text)
        {
            var space = c is ' ' or '\t' or '\r' or '\n';
            if (space && afterSpace) continue;
            sb.Append(space ? ' ' : c);
            afterSpace = space;
        }
        return sb.ToString();
    }
}

/// <summary>Un archivo de LibreOffice/OpenOffice (.odt, .ods, .odp): su contenido y sus estilos con herencia.</summary>
public sealed class OdfPackage
{
    private const long MaxPart = 512L * 1024 * 1024;
    private readonly byte[] _bytes;
    private readonly Dictionary<(string Family, string Name), XElement> _styles = new();
    private readonly Dictionary<string, XElement> _defaults = new();

    public OdfPackage(byte[] bytes)
    {
        _bytes = bytes;
        if (Load("META-INF/manifest.xml") is { } manifest && manifest.Descendants().Any(e => e.Name.LocalName == "encryption-data"))
            throw new InvalidDataException("El documento está protegido con contraseña. Quítela en LibreOffice y vuelva a abrirlo.");
        Content = Load("content.xml") ?? throw new InvalidDataException("El archivo no es un documento OpenDocument válido.");
        Styles = Load("styles.xml") ?? new XElement("empty");
        // Los estilos automáticos del contenido ganan a los del mismo nombre en styles.xml.
        foreach (var root in new[] { Styles, Content })
        foreach (var style in root.Elements().Where(e => e.Name == Odf.Office + "styles" || e.Name == Odf.Office + "automatic-styles").Elements())
        {
            var family = (string?)style.Attribute(Odf.Style + "family") ?? style.Name.LocalName;
            if (style.Name == Odf.Style + "default-style") _defaults[family] = style;
            else if ((string?)style.Attribute(Odf.Style + "name") is { } name) _styles[(family, name)] = style;
        }
    }

    public XElement Content { get; }
    public XElement Styles { get; }
    public XElement? Body => Content.Element(Odf.Office + "body");
    public string Title => Meta("title");
    public string Author => Meta("creator");

    private string Meta(string name) => Load("meta.xml")?.Descendants().FirstOrDefault(e => e.Name.LocalName == name)?.Value ?? "";

    public byte[]? File(string? name)
    {
        if (string.IsNullOrEmpty(name)) return null;
        try
        {
            using var zip = new ZipArchive(new MemoryStream(_bytes), ZipArchiveMode.Read);
            var entry = zip.GetEntry(name.StartsWith("./") ? name[2..] : name);
            if (entry is null) return null;
            if (entry.Length > MaxPart) throw new InvalidDataException("El documento contiene una parte demasiado grande.");
            using var stream = entry.Open();
            using var ms = new MemoryStream();
            var buffer = new byte[81920];
            for (int read; (read = stream.Read(buffer)) > 0;)
            {
                if (ms.Length + read > MaxPart) throw new InvalidDataException("El documento contiene una parte demasiado grande.");
                ms.Write(buffer, 0, read);
            }
            return ms.ToArray();
        }
        catch (Exception ex) when (ex is IOException or NotSupportedException)
        {
            throw new InvalidDataException("El archivo está dañado y no se puede leer.", ex);
        }
    }

    private XElement? Load(string name)
    {
        if (File(name) is not { } data) return null;
        try
        {
            var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Ignore, XmlResolver = null };
            // Un anidado absurdo agotaría la pila al recorrerlo.
            using (var check = XmlReader.Create(new MemoryStream(data), settings))
                while (check.Read())
                    if (check.Depth > 300) throw new InvalidDataException("El archivo está dañado y no se puede leer.");
            using var reader = XmlReader.Create(new MemoryStream(data), settings);
            return XDocument.Load(reader, LoadOptions.PreserveWhitespace).Root;
        }
        catch (XmlException ex)
        {
            throw new InvalidDataException("El archivo está dañado y no se puede leer.", ex);
        }
    }

    public XElement? Find(string family, string? name) => name is null ? null : _styles.GetValueOrDefault((family, name));

    /// <summary>El estilo, sus padres y, por último, el predeterminado de la familia.</summary>
    public IEnumerable<XElement> Chain(string family, string? name, bool includeDefault = true)
    {
        var seen = new HashSet<string>();
        for (; name is not null && seen.Add(name) && Find(family, name) is { } style; name = (string?)style.Attribute(Odf.Style + "parent-style-name")) yield return style;
        if (includeDefault && _defaults.TryGetValue(family, out var fallback)) yield return fallback;
    }

    /// <summary>Primer valor de la propiedad siguiendo la herencia.</summary>
    public string? Property(string family, string? style, XName property, bool includeDefault = true) =>
        Chain(family, style, includeDefault).Elements().Where(e => e.Name.LocalName.EndsWith("-properties")).Select(e => (string?)e.Attribute(property)).FirstOrDefault(v => v is not null);

    public static string ImageType(byte[] data) => data switch
    {
        [0x89, 0x50, ..] => "image/png",
        [0xFF, 0xD8, ..] => "image/jpeg",
        [0x47, 0x49, 0x46, ..] => "image/gif",
        [0x42, 0x4D, ..] => "image/bmp",
        [0x01, 0, 0, 0, ..] => "image/x-emf",
        [0xD7, 0xCD, 0xC6, 0x9A, ..] => "image/x-wmf",
        _ => "image/png",
    };
}
