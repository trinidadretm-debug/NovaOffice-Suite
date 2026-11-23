using System.Text;
using System.Text.RegularExpressions;

namespace NovaOffice.Core.Modules;

/// <summary>Cambio propuesto por la IA al corregir: se muestra al usuario para aceptarlo o rechazarlo.</summary>
public sealed record TextCorrection(string Original, string Replacement, string Reason);

/// <summary>Diapositiva propuesta por la IA al crear una presentación.</summary>
public sealed record OutlineSlide(string Title, IReadOnlyList<string> Bullets, string Notes);

/// <summary>
/// Documento con el que puede trabajar el asistente de IA. El asistente nunca modifica el documento
/// por su cuenta: estos métodos sólo se llaman cuando el usuario pulsa Insertar, Reemplazar o Aplicar,
/// y cada uno debe quedar como un único paso que se deshace con Ctrl+Z.
/// </summary>
public interface IAssistantTarget
{
    bool HasTextSelection { get; }
    string GetSelectedText();

    /// <summary>Texto del documento (recortado a <paramref name="maxChars"/>) para dar contexto a la IA.</summary>
    string GetDocumentText(int maxChars);

    /// <summary>¿Se puede reemplazar la selección por un texto nuevo?</summary>
    bool CanReplaceSelection { get; }

    /// <summary>Inserta el texto después de la selección o en la posición actual.</summary>
    void InsertText(string text);

    void ReplaceSelection(string text);

    /// <summary>Aplica las correcciones aceptadas (en la selección o en todo el documento). Devuelve cuántas se aplicaron.</summary>
    int ApplyCorrections(IReadOnlyList<TextCorrection> corrections, bool selectionOnly);

    /// <summary>
    /// Fragmentos para traducir conservando el formato. Un fragmento con varios tramos de formato
    /// los marca como &lt;r0&gt;…&lt;/r0&gt;&lt;r1&gt;…&lt;/r1&gt;; la traducción debe conservar las marcas.
    /// </summary>
    IReadOnlyList<string> GetTranslationSegments(bool selectionOnly);

    /// <summary>Sustituye los fragmentos por su traducción (mismo orden y cantidad) en un solo paso deshacible.</summary>
    void ApplyTranslation(IReadOnlyList<string> translated, bool selectionOnly);
}

/// <summary>NovaCalc: fórmulas a partir de una descripción, explicación de fórmulas y análisis de datos.</summary>
public interface IFormulaAssistantTarget
{
    string ActiveCellAddress { get; }
    string? ActiveCellFormula { get; }

    /// <summary>Encabezados y primeras filas de la hoja, con sus direcciones (A1, B1…), para que la IA escriba la fórmula.</summary>
    string DescribeSheet(int maxRows);

    /// <summary>La selección como tabla separada por tabuladores.</summary>
    string SelectionAsTable(int maxRows);

    void SetActiveCellFormula(string formula);
}

/// <summary>NovaSlides: crear diapositivas a partir de un tema y redactar notas del orador.</summary>
public interface IPresentationAssistantTarget
{
    string CurrentSlideText { get; }
    void SetCurrentSlideNotes(string notes);
    void AddSlides(IReadOnlyList<OutlineSlide> slides);
}

/// <summary>NovaPDF: traducir conservando el diseño (los textos se sustituyen en su sitio).</summary>
public interface IPdfAssistantTarget
{
    /// <summary>Añade el texto como nota en la página actual (para guardar un resumen o una respuesta).</summary>
    void AddNote(string title, string text);
}

/// <summary>
/// Las pestañas «IA» de cada módulo piden al shell que abra el asistente con una tarea
/// (redactar, resumir, traducir, fórmula…). El shell escucha este evento.
/// </summary>
public static class AssistantRequests
{
    public static event Action<IDocumentTab, string>? Requested;

    public static void Request(IDocumentTab document, string action) => Requested?.Invoke(document, action);
}

/// <summary>Marcas de tramos de formato en los fragmentos a traducir: &lt;r0&gt;…&lt;/r0&gt;&lt;r1&gt;…&lt;/r1&gt;.</summary>
public static class AssistantSegments
{
    /// <summary>Une los tramos de un párrafo. Un único tramo no lleva marcas.</summary>
    public static string Encode(IReadOnlyList<string> runs)
    {
        if (runs.Count == 1) return runs[0];
        var sb = new StringBuilder();
        for (var i = 0; i < runs.Count; i++) sb.Append($"<r{i}>").Append(runs[i]).Append($"</r{i}>");
        return sb.ToString();
    }

    /// <summary>
    /// Separa la traducción en tramos. Si las marcas no vuelven completas, todo el texto va al primer tramo
    /// (se pierde el formato interno del párrafo, pero nunca el texto).
    /// </summary>
    public static IReadOnlyList<string> Decode(string translated, int runCount)
    {
        if (runCount <= 1) return new[] { Strip(translated) };
        var parts = new string[runCount];
        for (var i = 0; i < runCount; i++)
        {
            var m = Regex.Match(translated, $@"<r{i}>(.*?)</r{i}>", RegexOptions.Singleline);
            if (!m.Success)
            {
                var all = new string[runCount];
                all[0] = Strip(translated);
                for (var k = 1; k < runCount; k++) all[k] = "";
                return all;
            }
            parts[i] = m.Groups[1].Value;
        }
        return parts;
    }

    public static string Strip(string text) => Regex.Replace(text, @"</?r\d+>", "");
}
