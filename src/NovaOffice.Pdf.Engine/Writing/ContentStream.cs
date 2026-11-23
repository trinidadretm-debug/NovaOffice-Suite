using System.Text;
using System.Windows.Media;

namespace NovaOffice.Pdf.Engine.Writing;

/// <summary>Flujo de contenido (de una página o de un grupo de transparencia) y los recursos que usa.</summary>
internal sealed class ContentStream
{
    public StringBuilder Ops { get; } = new();
    public Dictionary<string, int> Fonts { get; } = new();
    public Dictionary<string, int> XObjects { get; } = new();
    public Dictionary<string, int> ExtGStates { get; } = new();
    public Dictionary<string, int> Patterns { get; } = new();
    public bool UsesTransparency { get; set; }

    public ContentStream Op(string op)
    {
        Ops.Append(op).Append('\n');
        return this;
    }

    public void Cm(Matrix m)
    {
        if (m.IsIdentity) return;
        Ops.Append(PdfSyntax.Num(m.M11)).Append(' ').Append(PdfSyntax.Num(m.M12)).Append(' ').Append(PdfSyntax.Num(m.M21)).Append(' ')
            .Append(PdfSyntax.Num(m.M22)).Append(' ').Append(PdfSyntax.Num(m.OffsetX)).Append(' ').Append(PdfSyntax.Num(m.OffsetY)).Append(" cm\n");
    }

    public void Rgb(Color c, bool stroke) =>
        Ops.Append(PdfSyntax.Num(c.R / 255.0)).Append(' ').Append(PdfSyntax.Num(c.G / 255.0)).Append(' ').Append(PdfSyntax.Num(c.B / 255.0)).Append(stroke ? " RG\n" : " rg\n");

    public string Resources()
    {
        var sb = new StringBuilder("<<");
        if (Fonts.Count > 0) sb.Append("/Font <<").Append(string.Join(' ', Fonts.Select(f => $"/{f.Key} {f.Value} 0 R"))).Append(">> ");
        if (XObjects.Count > 0) sb.Append("/XObject <<").Append(string.Join(' ', XObjects.Select(f => $"/{f.Key} {f.Value} 0 R"))).Append(">> ");
        if (ExtGStates.Count > 0) sb.Append("/ExtGState <<").Append(string.Join(' ', ExtGStates.Select(f => $"/{f.Key} {f.Value} 0 R"))).Append(">> ");
        if (Patterns.Count > 0) sb.Append("/Pattern <<").Append(string.Join(' ', Patterns.Select(f => $"/{f.Key} {f.Value} 0 R"))).Append(">> ");
        sb.Append("/ProcSet [/PDF /Text /ImageB /ImageC]>>");
        return sb.ToString();
    }

    public byte[] Bytes() => Encoding.Latin1.GetBytes(Ops.ToString());
}
