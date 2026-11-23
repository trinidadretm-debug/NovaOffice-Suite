using System.Text;
using System.Windows.Media;

namespace NovaOffice.Pdf.Engine.Writing;

/// <summary>
/// Incrusta las fuentes TrueType usadas como Type0/CIDFontType2 con Identity-H: los códigos
/// del PDF son los identificadores de glifo de WPF, así se respeta exactamente el texto
/// compuesto (ligaduras, interletrado). El subconjunto lo calcula WPF y aquí se le quitan
/// las tablas que el PDF no necesita.
/// </summary>
internal sealed class FontEmbedder
{
    private readonly PdfFileWriter _file;
    private readonly Dictionary<string, EmbeddedFont> _fonts = new();
    private readonly Dictionary<GlyphTypeface, EmbeddedFont?> _byFace = new(ReferenceEqualityComparer.Instance);

    public FontEmbedder(PdfFileWriter file) => _file = file;

    public sealed class EmbeddedFont
    {
        public required GlyphTypeface Face { get; init; }
        public required string Resource { get; init; }
        public required int Object { get; init; }
        public Dictionary<ushort, string> Unicode { get; } = new();
        public HashSet<ushort> Used { get; } = new();
        public bool CanEmbed { get; init; }

        private readonly Dictionary<ushort, double> _widths = new();
        private IDictionary<ushort, double>? _advance;

        /// <summary>Avance del glifo en unidades em (con caché: la tabla de WPF es lenta de consultar).</summary>
        public double Width(ushort glyph)
        {
            if (_widths.TryGetValue(glyph, out var w)) return w;
            _advance ??= Face.AdvanceWidths;
            w = _advance.TryGetValue(glyph, out var aw) ? aw : 0;
            _widths[glyph] = w;
            return w;
        }
    }

    /// <summary>Fuente registrada para la cara tipográfica, o null si no se puede incrustar (se dibujará como contornos).</summary>
    public EmbeddedFont? Get(GlyphTypeface face)
    {
        if (_byFace.TryGetValue(face, out var cached)) return cached;
        var result = Resolve(face);
        _byFace[face] = result;
        return result;
    }

    private EmbeddedFont? Resolve(GlyphTypeface face)
    {
        var key = face.FontUri + "|" + face.Style + "|" + face.Weight + "|" + face.Stretch;
        if (_fonts.TryGetValue(key, out var font)) return font.CanEmbed ? font : null;
        bool canEmbed;
        try
        {
            canEmbed = face.EmbeddingRights is not (System.Windows.Media.FontEmbeddingRight.RestrictedLicense)
                       && face.GlyphCount > 0 && IsTrueType(face);
        }
        catch (Exception ex) when (ex is IOException or NotSupportedException or UnauthorizedAccessException)
        {
            canEmbed = false;
        }
        font = new EmbeddedFont { Face = face, Resource = "F" + (_fonts.Count + 1), Object = canEmbed ? _file.Reserve() : 0, CanEmbed = canEmbed };
        _fonts[key] = font;
        return canEmbed ? font : null;
    }

    private static bool IsTrueType(GlyphTypeface face)
    {
        using var stream = face.GetFontStream();
        Span<byte> tag = stackalloc byte[4];
        if (stream.Read(tag) < 4) return false;
        // 0x00010000 = TrueType, "true", o colección "ttcf" (WPF elige la cara correcta al hacer el subconjunto).
        return (tag[0] == 0 && tag[1] == 1 && tag[2] == 0 && tag[3] == 0) || (tag[0] == 't' && tag[1] == 'r') || (tag[0] == 't' && tag[1] == 't');
    }

    public void WriteAll()
    {
        var tagIndex = 0;
        foreach (var font in _fonts.Values.Where(f => f.CanEmbed))
        {
            var face = font.Face;
            var glyphs = font.Used.Count == 0 ? new HashSet<ushort> { 0 } : new HashSet<ushort>(font.Used) { 0 };
            byte[] program;
            try
            {
                program = TrueTypeTrimmer.Trim(face.ComputeSubset(glyphs));
            }
            catch (Exception ex) when (ex is ArgumentException or IOException or NotSupportedException or InvalidOperationException or System.Security.SecurityException)
            {
                // WPF no pudo hacer el subconjunto: se incrusta la fuente completa.
                using var ms = new MemoryStream();
                face.GetFontStream().CopyTo(ms);
                program = TrueTypeTrimmer.Trim(ms.ToArray());
            }

            var familyName = face.Win32FamilyNames.Values.FirstOrDefault() ?? face.FamilyNames.Values.FirstOrDefault() ?? "Fuente";
            var faceName = face.Win32FaceNames.Values.FirstOrDefault() ?? "";
            var baseName = new string((familyName + (faceName is "" or "Regular" or "Normal" ? "" : "-" + faceName)).Where(c => c > 32 && c < 127 && !"()<>[]{}/%#".Contains(c)).ToArray());
            if (baseName.Length == 0) baseName = "Fuente";
            var tag = SubsetTag(tagIndex++);
            var name = tag + "+" + baseName;

            var fileObj = _file.AddStream($" /Length1 {program.Length}", program);
            var upm = 1000.0;
            var ascent = face.Baseline * upm;
            var descent = -(face.Height - face.Baseline) * upm;
            var cap = face.CapsHeight * upm;
            var italic = face.Style != System.Windows.FontStyles.Normal;
            var flags = 4 | (italic ? 64 : 0);
            var descriptor = _file.Add($"<</Type /FontDescriptor /FontName /{name} /Flags {flags} /FontBBox [{PdfSyntax.Num(-0.6 * upm)} {PdfSyntax.Num(descent)} {PdfSyntax.Num(2 * upm)} {PdfSyntax.Num(ascent)}] /ItalicAngle {(italic ? -12 : 0)} /Ascent {PdfSyntax.Num(ascent)} /Descent {PdfSyntax.Num(descent)} /CapHeight {PdfSyntax.Num(cap)} /StemV {(face.Weight.ToOpenTypeWeight() >= 600 ? 140 : 80)} /FontFile2 {PdfSyntax.Ref(fileObj)}>>");

            var widths = new StringBuilder("[");
            foreach (var g in glyphs.OrderBy(g => g))
            {
                var w = font.Width(g) * upm;
                widths.Append(g).Append(" [").Append(PdfSyntax.Num(Math.Round(w))).Append("] ");
            }
            widths.Append(']');
            var cid = _file.Add($"<</Type /Font /Subtype /CIDFontType2 /BaseFont /{name} /CIDSystemInfo <</Registry (Adobe) /Ordering (Identity) /Supplement 0>> /FontDescriptor {PdfSyntax.Ref(descriptor)} /CIDToGIDMap /Identity /DW 1000 /W {widths}>>");
            var toUnicode = _file.AddStream("", Encoding.ASCII.GetBytes(BuildToUnicode(font.Unicode)));
            _file.Set(font.Object, $"<</Type /Font /Subtype /Type0 /BaseFont /{name} /Encoding /Identity-H /DescendantFonts [{PdfSyntax.Ref(cid)}] /ToUnicode {PdfSyntax.Ref(toUnicode)}>>");
        }
    }

    private static string SubsetTag(int index)
    {
        var chars = new char[6];
        var n = index * 7919 + 12345;
        for (var i = 0; i < 6; i++)
        {
            chars[i] = (char)('A' + n % 26);
            n /= 26;
        }
        return new string(chars);
    }

    private static string BuildToUnicode(Dictionary<ushort, string> map)
    {
        var sb = new StringBuilder();
        sb.Append("/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n");
        sb.Append("/CIDSystemInfo <</Registry (Adobe) /Ordering (UCS) /Supplement 0>> def\n/CMapName /Adobe-Identity-UCS def\n/CMapType 2 def\n");
        sb.Append("1 begincodespacerange\n<0000> <FFFF>\nendcodespacerange\n");
        var entries = map.Where(e => e.Value.Length > 0).OrderBy(e => e.Key).ToList();
        for (var i = 0; i < entries.Count; i += 100)
        {
            var chunk = entries.Skip(i).Take(100).ToList();
            sb.Append(chunk.Count).Append(" beginbfchar\n");
            foreach (var (glyph, text) in chunk)
                sb.Append('<').Append(glyph.ToString("X4")).Append("> <").Append(Convert.ToHexString(Encoding.BigEndianUnicode.GetBytes(text))).Append(">\n");
            sb.Append("endbfchar\n");
        }
        sb.Append("endcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n");
        return sb.ToString();
    }
}

/// <summary>Quita de una fuente TrueType las tablas que un PDF no usa (mapas de bits, OpenType, nombres…).</summary>
internal static class TrueTypeTrimmer
{
    private static readonly string[] Keep = { "cvt ", "fpgm", "glyf", "head", "hhea", "hmtx", "loca", "maxp", "prep", "OS/2" };

    public static byte[] Trim(byte[] font)
    {
        if (font.Length < 12) return font;
        int Offset = 0;
        // Colección: se toma la primera cara (WPF ya devuelve una sola cara al hacer subconjuntos).
        if (font[0] == 't' && font[1] == 't' && font[2] == 'c' && font[3] == 'f') Offset = (int)U32(font, 12);
        var numTables = U16(font, Offset + 4);
        var tables = new List<(string Tag, byte[] Data)>();
        for (var i = 0; i < numTables; i++)
        {
            var rec = Offset + 12 + 16 * i;
            if (rec + 16 > font.Length) break;
            var tag = Encoding.ASCII.GetString(font, rec, 4);
            var off = (int)U32(font, rec + 8);
            var len = (int)U32(font, rec + 12);
            if (!Keep.Contains(tag) || off < 0 || len < 0 || off + len > font.Length) continue;
            var data = new byte[len];
            Buffer.BlockCopy(font, off, data, 0, len);
            tables.Add((tag, data));
        }
        if (!tables.Any(t => t.Tag == "glyf") || !tables.Any(t => t.Tag == "head")) return font;
        tables.Sort((a, b) => string.CompareOrdinal(a.Tag, b.Tag));

        var count = tables.Count;
        var entrySelector = (int)Math.Floor(Math.Log2(count));
        var searchRange = (1 << entrySelector) * 16;
        using var ms = new MemoryStream();
        void W16(int v) { ms.WriteByte((byte)(v >> 8)); ms.WriteByte((byte)v); }
        void W32(uint v) { W16((int)(v >> 16)); W16((int)(v & 0xFFFF)); }
        W32(0x00010000);
        W16(count);
        W16(searchRange);
        W16(entrySelector);
        W16(count * 16 - searchRange);
        var offset = 12 + 16 * count;
        var headOffset = 0;
        foreach (var (tag, data) in tables)
        {
            if (tag == "head")
            {
                headOffset = offset;
                for (var i = 8; i < 12 && i < data.Length; i++) data[i] = 0; // checkSumAdjustment se recalcula
            }
            ms.Write(Encoding.ASCII.GetBytes(tag));
            W32(Checksum(data));
            W32((uint)offset);
            W32((uint)data.Length);
            offset += (data.Length + 3) & ~3;
        }
        foreach (var (_, data) in tables)
        {
            ms.Write(data);
            for (var pad = data.Length; pad % 4 != 0; pad++) ms.WriteByte(0);
        }
        var result = ms.ToArray();
        var adjust = 0xB1B0AFBA - Checksum(result);
        result[headOffset + 8] = (byte)(adjust >> 24);
        result[headOffset + 9] = (byte)(adjust >> 16);
        result[headOffset + 10] = (byte)(adjust >> 8);
        result[headOffset + 11] = (byte)adjust;
        return result;
    }

    private static uint Checksum(byte[] data)
    {
        uint sum = 0;
        for (var i = 0; i < data.Length; i += 4)
        {
            uint v = 0;
            for (var j = 0; j < 4; j++) v = (v << 8) | (i + j < data.Length ? data[i + j] : (byte)0);
            sum = unchecked(sum + v);
        }
        return sum;
    }

    private static int U16(byte[] b, int o) => (b[o] << 8) | b[o + 1];
    private static uint U32(byte[] b, int o) => (uint)((b[o] << 24) | (b[o + 1] << 16) | (b[o + 2] << 8) | b[o + 3]);
}
