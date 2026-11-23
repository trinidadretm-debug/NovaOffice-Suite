using System.Text;
using PdfSharp.Pdf;
using PdfSharp.Pdf.Advanced;
using PdfSharp.Pdf.IO;

namespace NovaOffice.Pdf.Engine.Editing;

/// <summary>Utilidades de bajo nivel sobre PDFsharp.</summary>
internal static class SharpHelpers
{
    public static PdfDocument Open(byte[] bytes, PdfDocumentOpenMode mode = PdfDocumentOpenMode.Modify)
    {
        try
        {
            return PdfReader.Open(new MemoryStream(bytes), mode);
        }
        catch (Exception ex) when (ex is PdfReaderException or InvalidOperationException or NotSupportedException or FormatException)
        {
            throw new InvalidDataException("PDFsharp no pudo interpretar el documento: " + ex.Message, ex);
        }
    }

    public static byte[] Save(PdfDocument doc)
    {
        using var ms = new MemoryStream();
        doc.Save(ms, false);
        return ms.ToArray();
    }

    public static PdfItem? Deref(PdfItem? item) => item is PdfReference r ? r.Value : item;

    public static PdfDictionary? Dict(PdfItem? item) => Deref(item) as PdfDictionary;

    public static PdfArray? Array(PdfItem? item) => Deref(item) as PdfArray;

    /// <summary>Valor heredado por la jerarquía de campos (/FT, /Ff, /V, /DA…).</summary>
    public static PdfItem? Inherited(PdfDictionary dict, string key)
    {
        for (var d = dict; d is not null; d = Dict(d.Elements["/Parent"]))
            if (d.Elements.ContainsKey(key)) return Deref(d.Elements[key]);
        return null;
    }

    public static string Text(PdfItem? item) => Deref(item) switch
    {
        PdfString s => s.Value,
        PdfName n => n.Value.TrimStart('/'),
        PdfInteger i => i.Value.ToString(System.Globalization.CultureInfo.InvariantCulture),
        PdfReal r => r.Value.ToString(System.Globalization.CultureInfo.InvariantCulture),
        _ => "",
    };

    /// <summary>Cadena literal en WinAnsi (las fuentes estándar del PDF) con escapes.</summary>
    public static string WinAnsiLiteral(string text)
    {
        var sb = new StringBuilder("(");
        foreach (var ch in text)
        {
            int code = ch switch
            {
                '€' => 0x80, '‚' => 0x82, '„' => 0x84, '…' => 0x85, '‘' => 0x91, '’' => 0x92, '“' => 0x93, '”' => 0x94,
                '•' => 0x95, '–' => 0x96, '—' => 0x97, '™' => 0x99,
                _ => ch <= 0xFF ? ch : '?',
            };
            if (code is '(' or ')' or '\\') sb.Append('\\').Append((char)code);
            else if (code < 32 || code > 126) sb.Append('\\').Append(Convert.ToString(code, 8).PadLeft(3, '0'));
            else sb.Append((char)code);
        }
        return sb.Append(')').ToString();
    }

    public static PdfDictionary Helvetica(PdfDocument doc)
    {
        var font = new PdfDictionary(doc);
        font.Elements["/Type"] = new PdfName("/Font");
        font.Elements["/Subtype"] = new PdfName("/Type1");
        font.Elements["/BaseFont"] = new PdfName("/Helvetica");
        font.Elements["/Encoding"] = new PdfName("/WinAnsiEncoding");
        doc.Internals.AddObject(font);
        return font;
    }

    /// <summary>Crea un Form XObject (apariencia de anotación) con su flujo de contenido.</summary>
    public static PdfDictionary Form(PdfDocument doc, double width, double height, string content, PdfDictionary? resources = null)
    {
        var form = new PdfDictionary(doc);
        form.Elements["/Type"] = new PdfName("/XObject");
        form.Elements["/Subtype"] = new PdfName("/Form");
        form.Elements["/BBox"] = new PdfArray(doc, new PdfReal(0), new PdfReal(0), new PdfReal(width), new PdfReal(height));
        if (resources is not null) form.Elements["/Resources"] = resources;
        form.CreateStream(Encoding.Latin1.GetBytes(content));
        doc.Internals.AddObject(form);
        return form;
    }

    public static PdfArray RectArray(PdfDocument doc, double x1, double y1, double x2, double y2) =>
        new(doc, new PdfReal(Math.Min(x1, x2)), new PdfReal(Math.Min(y1, y2)), new PdfReal(Math.Max(x1, x2)), new PdfReal(Math.Max(y1, y2)));
}
