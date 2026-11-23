using System.Security;
using System.Text;

namespace NovaOffice.Pdf.Engine.Writing;

/// <summary>Piezas de PDF/A-2b: perfil de color sRGB (generado aquí, sin depender de archivos del sistema) y metadatos XMP.</summary>
internal static class PdfA
{
    private static byte[]? _srgb;

    /// <summary>Perfil ICC v2 de monitor sRGB (primarios adaptados a D50 y curva sRGB en tabla de 1024 puntos).</summary>
    public static byte[] SrgbProfile() => _srgb ??= BuildSrgb();

    private static byte[] BuildSrgb()
    {
        var tags = new List<(string Sig, byte[] Data)>
        {
            ("desc", Desc("sRGB IEC61966-2.1 (NovaOffice)")),
            ("cprt", Text("Sin derechos reservados. Generado por NovaOffice Suite.")),
            ("wtpt", Xyz(0.9642, 1.0, 0.8249)),
            ("rXYZ", Xyz(0.4361, 0.2225, 0.0139)),
            ("gXYZ", Xyz(0.3851, 0.7169, 0.0971)),
            ("bXYZ", Xyz(0.1431, 0.0606, 0.7141)),
        };
        var curve = Curve();
        var tagCount = tags.Count + 3;
        var offset = 128 + 4 + 12 * tagCount;
        using var body = new MemoryStream();
        var table = new List<(string Sig, int Offset, int Length)>();
        foreach (var (sig, data) in tags)
        {
            table.Add((sig, offset + (int)body.Length, data.Length));
            body.Write(data);
            while (body.Length % 4 != 0) body.WriteByte(0);
        }
        var curveOffset = offset + (int)body.Length;
        body.Write(curve);
        while (body.Length % 4 != 0) body.WriteByte(0);
        foreach (var sig in new[] { "rTRC", "gTRC", "bTRC" }) table.Add((sig, curveOffset, curve.Length));

        var size = offset + (int)body.Length;
        using var ms = new MemoryStream();
        void U32(uint v) { ms.WriteByte((byte)(v >> 24)); ms.WriteByte((byte)(v >> 16)); ms.WriteByte((byte)(v >> 8)); ms.WriteByte((byte)v); }
        void U16(int v) { ms.WriteByte((byte)(v >> 8)); ms.WriteByte((byte)v); }
        void Sig(string s) => ms.Write(Encoding.ASCII.GetBytes(s));
        U32((uint)size);
        U32(0);                      // CMM preferido
        U32(0x02100000);             // versión 2.1
        Sig("mntr"); Sig("RGB "); Sig("XYZ ");
        U16(2026); U16(1); U16(1); U16(0); U16(0); U16(0);
        Sig("acsp");
        Sig("MSFT");
        U32(0); U32(0); U32(0); U32(0); U32(0); // indicadores, fabricante, modelo, atributos (8 bytes)
        U32(0);                      // intención: perceptual
        U32(Fixed(0.9642)); U32(Fixed(1.0)); U32(Fixed(0.8249));
        U32(0);                      // creador
        while (ms.Length < 128) ms.WriteByte(0);
        U32((uint)tagCount);
        foreach (var (sig, off, len) in table) { Sig(sig); U32((uint)off); U32((uint)len); }
        ms.Write(body.ToArray());
        return ms.ToArray();
    }

    private static uint Fixed(double v) => (uint)(int)Math.Round(v * 65536);

    private static byte[] Xyz(double x, double y, double z)
    {
        var b = new byte[20];
        Encoding.ASCII.GetBytes("XYZ ").CopyTo(b, 0);
        Put32(b, 8, Fixed(x));
        Put32(b, 12, Fixed(y));
        Put32(b, 16, Fixed(z));
        return b;
    }

    private static byte[] Curve()
    {
        const int n = 1024;
        var b = new byte[12 + 2 * n];
        Encoding.ASCII.GetBytes("curv").CopyTo(b, 0);
        Put32(b, 8, n);
        for (var i = 0; i < n; i++)
        {
            var v = i / (double)(n - 1);
            var linear = v <= 0.04045 ? v / 12.92 : Math.Pow((v + 0.055) / 1.055, 2.4);
            var u = (int)Math.Round(linear * 65535);
            b[12 + 2 * i] = (byte)(u >> 8);
            b[13 + 2 * i] = (byte)u;
        }
        return b;
    }

    private static byte[] Desc(string text)
    {
        var ascii = Encoding.ASCII.GetBytes(text + "\0");
        var b = new byte[12 + ascii.Length + 4 + 4 + 2 + 1 + 67];
        Encoding.ASCII.GetBytes("desc").CopyTo(b, 0);
        Put32(b, 8, (uint)ascii.Length);
        ascii.CopyTo(b, 12);
        return b;
    }

    private static byte[] Text(string text)
    {
        var ascii = Encoding.ASCII.GetBytes(text + "\0");
        var b = new byte[8 + ascii.Length];
        Encoding.ASCII.GetBytes("text").CopyTo(b, 0);
        ascii.CopyTo(b, 8);
        return b;
    }

    private static void Put32(byte[] b, int o, uint v)
    {
        b[o] = (byte)(v >> 24);
        b[o + 1] = (byte)(v >> 16);
        b[o + 2] = (byte)(v >> 8);
        b[o + 3] = (byte)v;
    }

    /// <summary>Metadatos XMP. Deben coincidir con el diccionario /Info.</summary>
    public static string Xmp(string title, string author, string subject, string keywords, string producer, string creatorTool, DateTimeOffset created, bool pdfA)
    {
        static string E(string s) => SecurityElement.Escape(s) ?? "";
        var sb = new StringBuilder();
        sb.Append("<?xpacket begin=\"﻿\" id=\"W5M0MpCehiHzreSzNTczkc9d\"?>\n");
        sb.Append("<x:xmpmeta xmlns:x=\"adobe:ns:meta/\">\n<rdf:RDF xmlns:rdf=\"http://www.w3.org/1999/02/22-rdf-syntax-ns#\">\n");
        sb.Append("<rdf:Description rdf:about=\"\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:xmp=\"http://ns.adobe.com/xap/1.0/\" xmlns:pdf=\"http://ns.adobe.com/pdf/1.3/\"");
        if (pdfA) sb.Append(" xmlns:pdfaid=\"http://www.aiim.org/pdfa/ns/id/\"");
        sb.Append(">\n");
        sb.Append("<dc:format>application/pdf</dc:format>\n");
        if (title.Length > 0) sb.Append("<dc:title><rdf:Alt><rdf:li xml:lang=\"x-default\">").Append(E(title)).Append("</rdf:li></rdf:Alt></dc:title>\n");
        if (author.Length > 0) sb.Append("<dc:creator><rdf:Seq><rdf:li>").Append(E(author)).Append("</rdf:li></rdf:Seq></dc:creator>\n");
        if (subject.Length > 0) sb.Append("<dc:description><rdf:Alt><rdf:li xml:lang=\"x-default\">").Append(E(subject)).Append("</rdf:li></rdf:Alt></dc:description>\n");
        if (keywords.Length > 0) sb.Append("<pdf:Keywords>").Append(E(keywords)).Append("</pdf:Keywords>\n");
        sb.Append("<pdf:Producer>").Append(E(producer)).Append("</pdf:Producer>\n");
        sb.Append("<xmp:CreatorTool>").Append(E(creatorTool)).Append("</xmp:CreatorTool>\n");
        sb.Append("<xmp:CreateDate>").Append(PdfSyntax.XmpDate(created)).Append("</xmp:CreateDate>\n");
        sb.Append("<xmp:ModifyDate>").Append(PdfSyntax.XmpDate(created)).Append("</xmp:ModifyDate>\n");
        if (pdfA) sb.Append("<pdfaid:part>2</pdfaid:part>\n<pdfaid:conformance>B</pdfaid:conformance>\n");
        sb.Append("</rdf:Description>\n</rdf:RDF>\n</x:xmpmeta>\n");
        for (var i = 0; i < 20; i++) sb.Append("                                                                                \n");
        sb.Append("<?xpacket end=\"w\"?>");
        return sb.ToString();
    }
}
