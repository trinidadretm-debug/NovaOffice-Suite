using System.Globalization;
using System.IO.Compression;
using System.Text;

namespace NovaOffice.Pdf.Engine.Writing;

/// <summary>
/// Escritor de archivos PDF de bajo nivel: objetos numerados, flujos comprimidos con Flate,
/// tabla xref clásica y tráiler con /ID (obligatorio en PDF/A).
/// </summary>
internal sealed class PdfFileWriter
{
    private readonly List<byte[]?> _objects = new();

    public int Reserve()
    {
        _objects.Add(null);
        return _objects.Count;
    }

    public int Add(string body)
    {
        var n = Reserve();
        Set(n, body);
        return n;
    }

    public void Set(int number, string body) => _objects[number - 1] = Latin1(body);

    public int AddStream(string dictionary, byte[] data, bool compress = true)
    {
        var n = Reserve();
        SetStream(n, dictionary, data, compress);
        return n;
    }

    /// <summary>Flujo: <paramref name="dictionary"/> sin /Length ni /Filter (se añaden aquí).</summary>
    public void SetStream(int number, string dictionary, byte[] data, bool compress = true, string? filter = null)
    {
        var payload = data;
        if (compress && filter is null)
        {
            payload = Deflate(data);
            filter = "/FlateDecode";
        }
        var head = Latin1($"<<{dictionary} /Length {payload.Length}{(filter is null ? "" : " /Filter " + filter)}>>\nstream\n");
        var tail = Latin1("\nendstream");
        var all = new byte[head.Length + payload.Length + tail.Length];
        Buffer.BlockCopy(head, 0, all, 0, head.Length);
        Buffer.BlockCopy(payload, 0, all, head.Length, payload.Length);
        Buffer.BlockCopy(tail, 0, all, head.Length + payload.Length, tail.Length);
        _objects[number - 1] = all;
    }

    public static byte[] Deflate(byte[] data)
    {
        using var ms = new MemoryStream();
        using (var z = new ZLibStream(ms, CompressionLevel.Optimal, leaveOpen: true)) z.Write(data, 0, data.Length);
        return ms.ToArray();
    }

    public byte[] Build(int catalog, int? info, byte[] id)
    {
        using var ms = new MemoryStream();
        // Comentario binario tras la cabecera (4 bytes > 127), exigido por PDF/A.
        ms.Write(Latin1("%PDF-1.7\n%âãÏÓ\n"));
        var offsets = new long[_objects.Count];
        for (var i = 0; i < _objects.Count; i++)
        {
            var body = _objects[i] ?? Latin1("null");
            offsets[i] = ms.Position;
            ms.Write(Latin1($"{i + 1} 0 obj\n"));
            ms.Write(body);
            ms.Write(Latin1("\nendobj\n"));
        }
        var xref = ms.Position;
        var sb = new StringBuilder();
        sb.Append("xref\n0 ").Append(_objects.Count + 1).Append('\n');
        sb.Append("0000000000 65535 f\r\n");
        foreach (var offset in offsets) sb.Append(offset.ToString("D10", CultureInfo.InvariantCulture)).Append(" 00000 n\r\n");
        var hex = Convert.ToHexString(id);
        sb.Append("trailer\n<</Size ").Append(_objects.Count + 1).Append(" /Root ").Append(catalog).Append(" 0 R");
        if (info is not null) sb.Append(" /Info ").Append(info).Append(" 0 R");
        sb.Append(" /ID [<").Append(hex).Append("> <").Append(hex).Append(">]>>\n");
        sb.Append("startxref\n").Append(xref).Append("\n%%EOF\n");
        ms.Write(Latin1(sb.ToString()));
        return ms.ToArray();
    }

    public static byte[] Latin1(string s) => Encoding.Latin1.GetBytes(s);
}

/// <summary>Formateo de valores PDF.</summary>
internal static class PdfSyntax
{
    public static string Num(double value)
    {
        if (double.IsNaN(value) || double.IsInfinity(value)) value = 0;
        if (Math.Abs(value) < 0.00005) return "0";
        var s = value.ToString("0.####", CultureInfo.InvariantCulture);
        return s == "-0" ? "0" : s;
    }

    public static string Ref(int n) => n + " 0 R";

    /// <summary>Cadena de texto (UTF-16BE con BOM, en hexadecimal): válida para cualquier idioma.</summary>
    public static string Text(string value)
    {
        var bytes = Encoding.BigEndianUnicode.GetBytes(value);
        return "<FEFF" + Convert.ToHexString(bytes) + ">";
    }

    /// <summary>Cadena ASCII literal con escapes (URI, nombres de archivo…).</summary>
    public static string Literal(string value)
    {
        var sb = new StringBuilder("(");
        foreach (var ch in value)
        {
            if (ch is '(' or ')' or '\\') sb.Append('\\').Append(ch);
            else if (ch < 32 || ch > 126) sb.Append('\\').Append(Convert.ToString(ch & 0xFF, 8).PadLeft(3, '0'));
            else sb.Append(ch);
        }
        return sb.Append(')').ToString();
    }

    public static string Name(string value)
    {
        var sb = new StringBuilder("/");
        foreach (var b in Encoding.UTF8.GetBytes(value))
        {
            if (b < 33 || b > 126 || "#()<>[]{}/%".Contains((char)b)) sb.Append('#').Append(b.ToString("X2"));
            else sb.Append((char)b);
        }
        return sb.ToString();
    }

    public static string Date(DateTimeOffset when)
    {
        var offset = when.Offset;
        var sign = offset < TimeSpan.Zero ? "-" : "+";
        var abs = offset.Duration();
        return $"D:{when:yyyyMMddHHmmss}{sign}{abs.Hours:D2}'{abs.Minutes:D2}'";
    }

    public static string XmpDate(DateTimeOffset when) => when.ToString("yyyy-MM-dd'T'HH:mm:sszzz", CultureInfo.InvariantCulture);
}
