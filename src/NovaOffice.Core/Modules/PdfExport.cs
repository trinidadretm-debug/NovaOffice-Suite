namespace NovaOffice.Core.Modules;

public enum PdfExportQuality { Standard, High, Minimum }

/// <summary>Opciones del diálogo "Guardar como PDF/PDF-A" (comunes y por módulo).</summary>
public sealed class PdfExportOptions
{
    /// <summary>PDF/A-2b para archivo a largo plazo (incompatible con contraseña).</summary>
    public bool PdfA { get; set; }
    public PdfExportQuality Quality { get; set; } = PdfExportQuality.Standard;

    /// <summary>Intervalo de páginas (base 1). Null = todas.</summary>
    public int? FromPage { get; set; }
    public int? ToPage { get; set; }

    public bool Bookmarks { get; set; } = true;
    public bool Hyperlinks { get; set; } = true;
    public bool Comments { get; set; }

    public string UserPassword { get; set; } = "";
    public string OwnerPassword { get; set; } = "";
    public bool AllowPrint { get; set; } = true;
    public bool AllowCopy { get; set; } = true;
    public bool AllowEdit { get; set; } = true;

    public bool OpenInNovaPdf { get; set; }
    public string Author { get; set; } = "";

    /// <summary>NovaCalc: "sheet" (hoja actual), "workbook" (todas) o "selection".</summary>
    public string CalcScope { get; set; } = "sheet";
    public bool CalcFitToPage { get; set; }
    public bool CalcLandscape { get; set; }

    /// <summary>NovaSlides: "slides", "notes" o "handouts".</summary>
    public string SlidesLayout { get; set; } = "slides";
    public int HandoutsPerPage { get; set; } = 6;

    public bool InRange(int pageNumber) =>
        (FromPage is null || pageNumber >= FromPage) && (ToPage is null || pageNumber <= ToPage);
}

/// <summary>Documento que sabe exportarse a PDF (NovaWriter, NovaCalc, NovaSlides).</summary>
public interface IPdfExportable
{
    /// <summary>NovaCalc: hay una selección de varias celdas que se puede exportar sola.</summary>
    bool HasSelection { get; }

    /// <summary>Genera el PDF (sin cifrar: la contraseña la aplica el shell).</summary>
    Task<byte[]> ExportPdfAsync(PdfExportOptions options, CancellationToken cancellationToken);
}
