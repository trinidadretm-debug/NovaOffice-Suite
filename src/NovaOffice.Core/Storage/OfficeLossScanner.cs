using System.IO.Compression;
using System.Xml;

namespace NovaOffice.Core.Storage;

/// <summary>
/// Busca en un archivo de Office lo que NovaOffice no sabe conservar, para avisar antes de guardar encima.
/// Sólo lee los nombres de las partes y recorre su XML: no interpreta el documento.
/// </summary>
public static class OfficeLossScanner
{
    public static IReadOnlyList<string> Scan(string path)
    {
        try
        {
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            return Scan(stream, Path.GetExtension(path));
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or InvalidDataException)
        {
            return Array.Empty<string>();
        }
    }

    public static IReadOnlyList<string> Scan(Stream stream, string extension)
    {
        var found = new SortedSet<string>(StringComparer.CurrentCulture);
        using var zip = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        var kind = extension.ToLowerInvariant() switch { ".xlsx" => 'x', ".docx" => 'w', ".pptx" => 'p', _ => ' ' };
        if (kind == ' ') return Array.Empty<string>();
        var masters = 0;
        foreach (var entry in zip.Entries)
        {
            var name = entry.FullName.Replace('\\', '/').TrimStart('/').ToLowerInvariant();
            if (name.EndsWith("vbaproject.bin")) found.Add("macros");
            if (name.Contains("/diagrams/data")) found.Add("diagramas SmartArt");
            if (kind == 'x') ScanWorkbookPart(name, found);
            else if (name.StartsWith("ppt/comments/")) found.Add("comentarios");
            else if (name.StartsWith("word/charts/chart")) found.Add("gráficos");
            else if (name.StartsWith("ppt/slidemasters/") && name.LastIndexOf('/') == 16 && name.EndsWith(".xml") && ++masters > 1) found.Add("varios patrones de diapositivas");
            if (!name.EndsWith(".xml") || name.Contains("/_rels/")) continue;
            try
            {
                using var part = entry.Open();
                using var reader = XmlReader.Create(part, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, IgnoreWhitespace = true, IgnoreComments = true });
                switch (kind)
                {
                    case 'x' when name.StartsWith("xl/"): ScanWorkbookXml(name, reader, found); break;
                    case 'w' when name.StartsWith("word/"): ScanDocumentXml(name, reader, found); break;
                    case 'p' when name.StartsWith("ppt/slides/") || name.StartsWith("ppt/slidelayouts/"): ScanSlideXml(name.StartsWith("ppt/slidelayouts/"), reader, found); break;
                }
            }
            catch (XmlException)
            {
                // Una parte ilegible ya la trata (o la rechaza) el lector del documento.
            }
        }
        return found.ToList();
    }

    private static void ScanWorkbookPart(string name, ISet<string> found)
    {
        if (name.StartsWith("xl/comments") || name.StartsWith("xl/threadedcomments")) found.Add("comentarios y notas de las celdas");
        else if (name.StartsWith("xl/tables/")) found.Add("tablas con nombre (los datos sí se conservan)");
        else if (name.StartsWith("xl/pivottables/")) found.Add("tablas dinámicas de Excel (quedan sus valores)");
        else if (name.StartsWith("xl/externallinks/")) found.Add("vínculos con otros libros");
        else if (name.StartsWith("xl/slicers/") || name.StartsWith("xl/timelines/")) found.Add("segmentaciones de datos");
        else if (name.StartsWith("xl/charts/chartex")) found.Add("gráficos especiales (embudo, mapa, cascada…)");
    }

    private static readonly HashSet<string> KnownRules = new() { "colorScale", "duplicateValues", "containsText", "cellIs" };

    private static void ScanWorkbookXml(string name, XmlReader r, ISet<string> found)
    {
        var sheet = name.StartsWith("xl/worksheets/");
        var drawing = name.StartsWith("xl/drawings/");
        if (!sheet && !drawing && name is not ("xl/workbook.xml" or "xl/sharedstrings.xml")) return;
        while (!r.EOF)
        {
            if (r.NodeType != XmlNodeType.Element) { r.Read(); continue; }
            switch (r.LocalName)
            {
                // Las celdas son casi todo el archivo y no hay nada que buscar en ellas.
                case "sheetData" when sheet: r.Skip(); continue;
                case "sheetFormatPr" when r.GetAttribute("outlineLevelRow") is not (null or "0") || r.GetAttribute("outlineLevelCol") is not (null or "0"):
                    found.Add("filas y columnas agrupadas (esquema)");
                    break;
                case "hyperlink" when sheet: found.Add("hipervínculos"); break;
                case "headerFooter" when sheet && !r.IsEmptyElement: found.Add("encabezados y pies de impresión"); break;
                case "rowBreaks" or "colBreaks" when sheet: found.Add("saltos de página"); break;
                case "dataValidation" when sheet && r.GetAttribute("type") == "custom": found.Add("validaciones con fórmula personalizada"); break;
                case "cfRule" when sheet && r.GetAttribute("type") is { } type && !KnownRules.Contains(type): found.Add("algunos formatos condicionales"); break;
                case "sp" or "cxnSp" or "grpSp" when drawing: found.Add("formas y cuadros de texto"); break;
                case "workbookProtection": found.Add("protección de la estructura del libro"); break;
                case "r" when name == "xl/sharedstrings.xml": found.Add("formatos distintos dentro de una misma celda"); return;
            }
            r.Read();
        }
    }

    private static readonly string[] KnownFields = { "PAGE", "NUMPAGES", "MERGEFIELD", "CITATION", "BIBLIOGRAPHY", "TOC", "PAGEREF", "HYPERLINK" };

    private static void ScanDocumentXml(string name, XmlReader r, ISet<string> found)
    {
        var body = name == "word/document.xml";
        var margin = name.StartsWith("word/header") || name.StartsWith("word/footer");
        if (!body && !margin && name != "word/settings.xml") return;
        var sections = 0;
        var fieldIsNew = false;
        while (r.Read())
        {
            if (r.NodeType != XmlNodeType.Element) continue;
            switch (r.LocalName)
            {
                case "txbxContent": found.Add("cuadros de texto"); break;
                case "wsp" or "wgp" or "shape" when r.NamespaceURI != "urn:schemas-microsoft-com:vml": found.Add("formas dibujadas"); break;
                case "oMath": found.Add("ecuaciones"); break;
                case "drawing" or "pict" when margin: found.Add("imágenes del encabezado o del pie"); break;
                case "tbl" when margin: found.Add("tablas del encabezado o del pie"); break;
                case "sectPr" when body && ++sections > 1: found.Add("secciones con distinto diseño de página (queda el de la última)"); break;
                case "titlePg" or "evenAndOddHeaders" when Attribute(r, "val") is not ("0" or "false" or "off"): found.Add("encabezados distintos en la primera página o en las pares"); break;
                case "pgBorders": found.Add("bordes de página"); break;
                case "bookmarkStart" when Attribute(r, "name") is { } mark && !mark.StartsWith('_'): found.Add("marcadores"); break;
                case "checkBox" or "dropDownList" or "comboBox" or "ffData" or "checkbox": found.Add("controles de formulario"); break;
                case "OLEObject": found.Add("objetos incrustados (queda su imagen)"); break;
                case "fldSimple": CheckField(Attribute(r, "instr") ?? "", found); break;
                case "fldChar": fieldIsNew = Attribute(r, "fldCharType") == "begin"; break;
                case "instrText" when fieldIsNew:
                    fieldIsNew = false; // el resto de los trozos continúan la misma instrucción
                    if (r.IsEmptyElement || !r.Read()) break;
                    if (r.NodeType is XmlNodeType.Text) CheckField(r.Value, found);
                    break;
            }
        }
    }

    private static void CheckField(string instruction, ISet<string> found)
    {
        var word = instruction.Trim().Split(' ', '\\')[0].ToUpperInvariant();
        if (word.Length > 1 && !KnownFields.Contains(word)) found.Add("campos automáticos (quedan como texto)");
    }

    private static void ScanSlideXml(bool layout, XmlReader r, ISet<string> found)
    {
        while (r.Read())
        {
            if (r.NodeType != XmlNodeType.Element) continue;
            if (layout)
            {
                // Los marcadores del diseño se generan solos; las imágenes propias de un diseño, no.
                if (r.LocalName == "pic") found.Add("imágenes de los diseños de diapositiva");
                continue;
            }
            switch (r.LocalName)
            {
                case "hlinkClick" when r.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships") is { Length: > 0 }
                                       && r.GetAttribute("action") is not "ppaction://media": found.Add("hipervínculos"); break;
                case "custGeom": found.Add("formas libres (quedan como rectángulos)"); break;
                case "gradFill": found.Add("rellenos degradados (quedan lisos)"); break;
                case "oleObj": found.Add("objetos incrustados"); break;
                case "oMath": found.Add("ecuaciones"); break;
                case "cTn" when r.GetAttribute("presetClass") is { } preset and not ("entr" or "mediacall"): found.Add("animaciones de énfasis, salida o recorrido"); break;
            }
        }
    }

    /// <summary>Atributo por su nombre local (en Word llevan prefijo).</summary>
    private static string? Attribute(XmlReader r, string name)
    {
        string? value = null;
        for (var ok = r.MoveToFirstAttribute(); ok; ok = r.MoveToNextAttribute())
            if (r.LocalName == name) { value = r.Value; break; }
        r.MoveToElement();
        return value;
    }
}
