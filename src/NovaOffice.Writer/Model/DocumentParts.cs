using System.Windows;
using System.Windows.Documents;
using CommunityToolkit.Mvvm.ComponentModel;

namespace NovaOffice.Writer.Model;

/// <summary>Conversión de unidades. WPF usa DIP (1/96 de pulgada).</summary>
public static class Units
{
    public const double DipPerInch = 96.0;
    public static double PtToDip(double pt) => pt * 96.0 / 72.0;
    public static double DipToPt(double dip) => dip * 72.0 / 96.0;
    public static double TwipsToDip(double twips) => twips / 15.0;
    public static int DipToTwips(double dip) => (int)Math.Round(dip * 15.0);
    public static long DipToEmu(double dip) => (long)Math.Round(dip * 9525.0);
    public static double EmuToDip(long emu) => emu / 9525.0;
    public static double MmToDip(double mm) => mm / 25.4 * 96.0;
    public static double DipToCm(double dip) => dip / 96.0 * 2.54;
    public static double CmToDip(double cm) => cm / 2.54 * 96.0;
}

public enum PaperKind { Letter, A4, Legal }

public enum PageOrientation { Portrait, Landscape }

/// <summary>Configuración de página: tamaño, orientación, márgenes y columnas.</summary>
public sealed class PageSetup
{
    public PaperKind Paper { get; set; } = PaperKind.Letter;
    public PageOrientation Orientation { get; set; } = PageOrientation.Portrait;
    public double MarginTop { get; set; } = 96;
    public double MarginBottom { get; set; } = 96;
    public double MarginLeft { get; set; } = 96;
    public double MarginRight { get; set; } = 96;
    public int Columns { get; set; } = 1;
    public double ColumnGap { get; set; } = 48;

    public static (double Width, double Height) PaperSize(PaperKind kind) => kind switch
    {
        PaperKind.A4 => (Units.MmToDip(210), Units.MmToDip(297)),
        PaperKind.Legal => (8.5 * 96, 14 * 96),
        _ => (8.5 * 96, 11 * 96),
    };

    public double Width => Orientation == PageOrientation.Portrait ? PaperSize(Paper).Width : PaperSize(Paper).Height;
    public double Height => Orientation == PageOrientation.Portrait ? PaperSize(Paper).Height : PaperSize(Paper).Width;
    public double ContentWidth => Math.Max(96, Width - MarginLeft - MarginRight);
    public double ContentHeight => Math.Max(96, Height - MarginTop - MarginBottom);

    public static PaperKind DetectPaper(double widthDip, double heightDip)
    {
        var shortSide = Math.Min(widthDip, heightDip);
        var longSide = Math.Max(widthDip, heightDip);
        return Enum.GetValues<PaperKind>()
            .OrderBy(k => Math.Abs(PaperSize(k).Width - shortSide) + Math.Abs(PaperSize(k).Height - longSide))
            .First();
    }

    public PageSetup Clone() => (PageSetup)MemberwiseClone();
}

public enum PageNumberPosition { None, FooterCenter, FooterRight, HeaderRight }

/// <summary>
/// Encabezado y pie de página. Los textos admiten los campos {PAGE} (número de página)
/// y {NUMPAGES} (total de páginas), que se exportan como campos reales de Word.
/// </summary>
public sealed class HeaderFooter
{
    public const string PageField = "{PAGE}";
    public const string NumPagesField = "{NUMPAGES}";

    public string HeaderText { get; set; } = "";
    public string FooterText { get; set; } = "";
    public PageNumberPosition PageNumbers { get; set; } = PageNumberPosition.None;

    public bool HasHeader => HeaderText.Length > 0 || PageNumbers == PageNumberPosition.HeaderRight;
    public bool HasFooter => FooterText.Length > 0 || PageNumbers is PageNumberPosition.FooterCenter or PageNumberPosition.FooterRight;

    public static string Resolve(string text, int page, int pages) =>
        text.Replace(PageField, page.ToString()).Replace(NumPagesField, pages.ToString());

    public HeaderFooter Clone() => (HeaderFooter)MemberwiseClone();
}

public enum TrackedChangeKind { Insert, Delete }

/// <summary>Se guarda en Run.Tag para marcar texto insertado o eliminado con control de cambios.</summary>
public sealed record TrackedChange(TrackedChangeKind Kind, string Author, DateTime Date);

/// <summary>Se guarda en Run.Tag de la marca (número volado) de una nota al pie o al final.</summary>
public sealed record FootnoteReference(int Id);

/// <summary>Imagen incrustada (Image.Tag).</summary>
public sealed record ImageData(byte[] Bytes, string ContentType);

/// <summary>Entrada de la tabla de contenido (TableRow.Tag).</summary>
public sealed record TocEntry(string Text, int Level, int? Page, Paragraph? Target);

/// <summary>Comentario anclado a un rango del documento. Los TextPointer siguen al texto al editar.</summary>
public sealed partial class DocComment : ObservableObject
{
    public DocComment(int id, string author, DateTime date, string text, TextPointer start, TextPointer end)
    {
        Id = id;
        Author = author;
        Date = date;
        _text = text;
        Start = start;
        End = end;
    }

    public int Id { get; }
    public string Author { get; }
    public DateTime Date { get; }
    public TextPointer Start { get; set; }
    public TextPointer End { get; set; }

    [ObservableProperty] private string _text;

    public string Initials => string.Concat(Author.Split(' ', StringSplitOptions.RemoveEmptyEntries).Take(2).Select(p => p[0]))
        .ToUpperInvariant();

    public string Quote
    {
        get
        {
            try
            {
                var quote = new TextRange(Start, End).Text.Trim();
                return quote.Length > 80 ? quote[..80] + "…" : quote;
            }
            catch (ArgumentException)
            {
                return "";
            }
        }
    }

    public void RefreshQuote() => OnPropertyChanged(nameof(Quote));
}

/// <summary>Nota al pie o nota al final. Su número se recalcula según el orden de aparición.</summary>
public sealed partial class Footnote : ObservableObject
{
    public Footnote(int id, string text, Run marker, bool isEndnote = false)
    {
        Id = id;
        _text = text;
        Marker = marker;
        IsEndnote = isEndnote;
    }

    public int Id { get; }

    /// <summary>Las notas al final se numeran aparte (i, ii, iii…) y se imprimen tras el texto.</summary>
    public bool IsEndnote { get; }

    public string Label => IsEndnote ? Roman(Number) : Number.ToString(System.Globalization.CultureInfo.InvariantCulture);
    public string Kind => IsEndnote ? "Nota al final" : "Nota al pie";

    private static string Roman(int n)
    {
        if (n is <= 0 or > 3999) return n.ToString(System.Globalization.CultureInfo.InvariantCulture);
        var text = new System.Text.StringBuilder();
        foreach (var (value, symbol) in new[] { (1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"), (50, "l"), (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i") })
            for (; n >= value; n -= value) text.Append(symbol);
        return text.ToString();
    }

    public Run Marker { get; set; }

    [ObservableProperty] private string _text;
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(Label))]
    private int _number;
}

/// <summary>Propiedades adjuntas propias de NovaWriter sobre los elementos del FlowDocument.</summary>
public static class WriterProps
{
    public static readonly DependencyProperty StyleIdProperty = DependencyProperty.RegisterAttached(
        "StyleId", typeof(string), typeof(WriterProps), new PropertyMetadata(StyleSet.NormalId));

    public static string GetStyleId(DependencyObject o) => (string)o.GetValue(StyleIdProperty);
    public static void SetStyleId(DependencyObject o, string value) => o.SetValue(StyleIdProperty, value);

    /// <summary>Interlineado como múltiplo (1 = sencillo, 1.15, 1.5, 2…).</summary>
    public static readonly DependencyProperty LineSpacingProperty = DependencyProperty.RegisterAttached(
        "LineSpacing", typeof(double), typeof(WriterProps), new PropertyMetadata(double.NaN));

    public static double GetLineSpacing(DependencyObject o) => (double)o.GetValue(LineSpacingProperty);
    public static void SetLineSpacing(DependencyObject o, double value) => o.SetValue(LineSpacingProperty, value);

    public static readonly DependencyProperty IsTocProperty = DependencyProperty.RegisterAttached(
        "IsToc", typeof(bool), typeof(WriterProps), new PropertyMetadata(false));

    /// <summary>Sección con la bibliografía generada a partir de las fuentes citadas.</summary>
    public static readonly DependencyProperty IsBibliographyProperty = DependencyProperty.RegisterAttached(
        "IsBibliography", typeof(bool), typeof(WriterProps), new PropertyMetadata(false));

    public static bool GetIsBibliography(DependencyObject o) => (bool)o.GetValue(IsBibliographyProperty);
    public static void SetIsBibliography(DependencyObject o, bool value) => o.SetValue(IsBibliographyProperty, value);

    public static bool GetIsToc(DependencyObject o) => (bool)o.GetValue(IsTocProperty);
    public static void SetIsToc(DependencyObject o, bool value) => o.SetValue(IsTocProperty, value);
}
