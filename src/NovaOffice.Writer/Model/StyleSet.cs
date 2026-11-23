using System.Windows;
using System.Windows.Documents;
using System.Windows.Media;

namespace NovaOffice.Writer.Model;

/// <summary>Definición editable de un estilo de párrafo (Normal, Título 1, Cita…).</summary>
public sealed class ParagraphStyleDef
{
    public string Id { get; set; } = "";
    public string Name { get; set; } = "";
    /// <summary>Nombre interno de Word ("heading 1"), que Word traduce a "Título 1".</summary>
    public string WordName { get; set; } = "";
    public string FontFamily { get; set; } = "Calibri";
    public double FontSizePt { get; set; } = 11;
    public bool Bold { get; set; }
    public bool Italic { get; set; }
    public string Color { get; set; } = "#000000";
    public double SpaceBeforePt { get; set; }
    public double SpaceAfterPt { get; set; } = 8;
    public double LineSpacing { get; set; } = 1.15;
    public double IndentLeftPt { get; set; }
    public int OutlineLevel { get; set; }
    public TextAlignment Alignment { get; set; } = TextAlignment.Left;

    public ParagraphStyleDef Clone() => (ParagraphStyleDef)MemberwiseClone();
}

public sealed class StyleSet
{
    public const string NormalId = "Normal";
    public const string TitleId = "Title";
    public const string Heading1Id = "Heading1";
    public const string Heading2Id = "Heading2";
    public const string Heading3Id = "Heading3";
    public const string QuoteId = "Quote";

    public List<ParagraphStyleDef> Styles { get; } = new();

    public ParagraphStyleDef Get(string? id) =>
        Styles.FirstOrDefault(s => s.Id == id) ?? Styles.First(s => s.Id == NormalId);

    public ParagraphStyleDef Normal => Get(NormalId);

    public static StyleSet CreateDefault()
    {
        var set = new StyleSet();
        set.Styles.AddRange(new[]
        {
            new ParagraphStyleDef { Id = NormalId, Name = "Normal", WordName = "Normal" },
            new ParagraphStyleDef { Id = TitleId, Name = "Título", WordName = "Title", FontFamily = "Calibri Light",
                FontSizePt = 28, Color = "#1F2A44", SpaceAfterPt = 6, LineSpacing = 1 },
            new ParagraphStyleDef { Id = Heading1Id, Name = "Título 1", WordName = "heading 1", FontFamily = "Calibri Light",
                FontSizePt = 16, Color = "#2B579A", SpaceBeforePt = 12, SpaceAfterPt = 4, LineSpacing = 1.08, OutlineLevel = 1 },
            new ParagraphStyleDef { Id = Heading2Id, Name = "Título 2", WordName = "heading 2", FontFamily = "Calibri Light",
                FontSizePt = 13, Color = "#2B579A", SpaceBeforePt = 8, SpaceAfterPt = 4, LineSpacing = 1.08, OutlineLevel = 2 },
            new ParagraphStyleDef { Id = Heading3Id, Name = "Título 3", WordName = "heading 3", FontFamily = "Calibri Light",
                FontSizePt = 12, Color = "#1F3763", SpaceBeforePt = 6, SpaceAfterPt = 2, LineSpacing = 1.08, OutlineLevel = 3 },
            new ParagraphStyleDef { Id = QuoteId, Name = "Cita", WordName = "Quote", Italic = true, Color = "#404040",
                SpaceBeforePt = 6, SpaceAfterPt = 8, IndentLeftPt = 36 },
        });
        return set;
    }

    public StyleSet Clone()
    {
        var copy = new StyleSet();
        copy.Styles.AddRange(Styles.Select(s => s.Clone()));
        return copy;
    }

    /// <summary>Busca nuestro estilo a partir del nombre interno de Word (sirve para documentos en cualquier idioma).</summary>
    public static string? FromWordName(string? wordName) => wordName?.Trim().ToLowerInvariant() switch
    {
        "normal" => NormalId,
        "title" => TitleId,
        "heading 1" => Heading1Id,
        "heading 2" => Heading2Id,
        "heading 3" => Heading3Id,
        "quote" or "intense quote" => QuoteId,
        _ => null,
    };

    /// <summary>Aplica el estilo al párrafo. Con <paramref name="clearDirect"/> quita el formato directo de sus caracteres.</summary>
    public void Apply(Paragraph paragraph, string styleId, bool clearDirect)
    {
        var s = Get(styleId);
        WriterProps.SetStyleId(paragraph, s.Id);
        paragraph.FontFamily = new FontFamily(s.FontFamily);
        paragraph.FontSize = Units.PtToDip(s.FontSizePt);
        paragraph.FontWeight = s.Bold ? FontWeights.Bold : FontWeights.Normal;
        paragraph.FontStyle = s.Italic ? FontStyles.Italic : FontStyles.Normal;
        paragraph.Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString(s.Color));
        paragraph.TextAlignment = s.Alignment;
        paragraph.Margin = new Thickness(Units.PtToDip(s.IndentLeftPt), Units.PtToDip(s.SpaceBeforePt), 0,
            Units.PtToDip(s.SpaceAfterPt));
        ApplyLineSpacing(paragraph, s.LineSpacing);

        if (!clearDirect) return;
        foreach (var inline in Descendants(paragraph.Inlines))
        {
            inline.ClearValue(TextElement.FontFamilyProperty);
            inline.ClearValue(TextElement.FontSizeProperty);
            inline.ClearValue(TextElement.FontWeightProperty);
            inline.ClearValue(TextElement.ForegroundProperty);
        }
    }

    public static void ApplyLineSpacing(Paragraph paragraph, double multiplier)
    {
        WriterProps.SetLineSpacing(paragraph, multiplier);
        paragraph.LineStackingStrategy = LineStackingStrategy.MaxHeight;
        paragraph.LineHeight = Math.Max(1, paragraph.FontSize * 1.22 * multiplier);
    }

    /// <summary>Interlineado efectivo del párrafo (propio o del estilo).</summary>
    public double LineSpacingOf(Paragraph paragraph)
    {
        var own = WriterProps.GetLineSpacing(paragraph);
        return double.IsNaN(own) ? Get(WriterProps.GetStyleId(paragraph)).LineSpacing : own;
    }

    public static IEnumerable<Inline> Descendants(InlineCollection inlines)
    {
        foreach (var inline in inlines)
        {
            yield return inline;
            if (inline is Span span)
                foreach (var child in Descendants(span.Inlines))
                    yield return child;
        }
    }
}
