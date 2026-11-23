using NovaOffice.Core.Modules;

namespace NovaOffice.Pdf.Engine.Writing;

/// <summary>Traduce las opciones del diálogo "Guardar como PDF" al constructor de PDF.</summary>
public static class PdfExportBridge
{
    public static PdfDocumentBuilder CreateBuilder(PdfExportOptions options, string title) =>
        new(new PdfBuildOptions
        {
            PdfA = options.PdfA,
            Quality = options.Quality switch
            {
                PdfExportQuality.High => PdfQuality.High,
                PdfExportQuality.Minimum => PdfQuality.Minimum,
                _ => PdfQuality.Standard,
            },
            Title = Path.GetFileNameWithoutExtension(title),
            Author = options.Author,
        });

    /// <summary>Lista de páginas (base 0) dentro del intervalo pedido.</summary>
    public static IReadOnlyList<int> PagesInRange(PdfExportOptions options, int pageCount) =>
        Enumerable.Range(0, pageCount).Where(i => options.InRange(i + 1)).ToList();
}
