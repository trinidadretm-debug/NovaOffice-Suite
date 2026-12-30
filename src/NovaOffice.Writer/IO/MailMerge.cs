using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using NovaOffice.Calc.Engine;
using NovaOffice.Calc.Engine.IO;
using NovaOffice.Writer.Model;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace NovaOffice.Writer.IO;

/// <summary>Lista de destinatarios: la primera fila de un libro de Excel o un CSV son los nombres de los campos.</summary>
public sealed class MergeData
{
    private MergeData(string name, IReadOnlyList<string> fields, IReadOnlyList<IReadOnlyDictionary<string, string>> records)
    {
        Name = name;
        Fields = fields;
        Records = records;
    }

    public string Name { get; }
    public IReadOnlyList<string> Fields { get; }
    public IReadOnlyList<IReadOnlyDictionary<string, string>> Records { get; }

    /// <exception cref="InvalidDataException">El archivo no tiene una fila de títulos y al menos una de datos.</exception>
    public static MergeData Load(string path)
    {
        var bytes = File.ReadAllBytes(path);
        var name = Path.GetFileName(path);
        if (Path.GetExtension(path).Equals(".csv", StringComparison.OrdinalIgnoreCase))
            return FromSheet(name, Csv.Import(bytes, "Datos").Sheets[0]);
        var workbook = XlsxReader.Read(bytes);
        return FromSheet(name, workbook.Sheets.FirstOrDefault(s => s.UsedRange is { Rows: > 1 }) ?? workbook.Sheets[0]);
    }

    public static MergeData FromSheet(string name, Worksheet sheet)
    {
        if (sheet.UsedRange is not { } used || used.Rows < 2)
            throw new InvalidDataException("La lista debe tener una fila de títulos (Nombre, Dirección…) y al menos una fila de datos.");
        var columns = Enumerable.Range(used.Col1, used.Cols).Select(c => (Column: c, Title: SheetOps.DisplayText(sheet, new CellRef(used.Row1, c)).Trim()))
            .Where(c => c.Title.Length > 0).DistinctBy(c => c.Title, StringComparer.OrdinalIgnoreCase).ToList();
        if (columns.Count == 0) throw new InvalidDataException("La primera fila debe tener los nombres de los campos.");
        var records = new List<IReadOnlyDictionary<string, string>>();
        for (var r = used.Row1 + 1; r <= used.Row2; r++)
        {
            if (sheet.HiddenRows.Contains(r)) continue; // filtradas en Excel: no se les escribe
            var record = columns.ToDictionary(c => c.Title, c => SheetOps.DisplayText(sheet, new CellRef(r, c.Column)), StringComparer.OrdinalIgnoreCase);
            if (record.Values.Any(v => v.Trim().Length > 0)) records.Add(record);
        }
        if (records.Count == 0) throw new InvalidDataException("La lista no tiene ninguna fila de datos.");
        return new MergeData(name, columns.Select(c => c.Title).ToList(), records);
    }
}

/// <summary>Combinar correspondencia: una copia del documento por cada fila de la lista.</summary>
public static class MailMerge
{
    /// <summary>Un solo documento con todas las copias, cada una en página nueva.</summary>
    public static byte[] Combine(WriterDocumentModel template, IReadOnlyList<IReadOnlyDictionary<string, string>> records)
    {
        using var ms = new MemoryStream();
        ms.Write(DocxWriter.ToBytes(template));
        using (var doc = WordprocessingDocument.Open(ms, true))
        {
            var main = doc.MainDocumentPart!;
            var body = main.Document!.Body!;
            var section = body.Elements<W.SectionProperties>().LastOrDefault();
            section?.Remove();
            var content = body.ChildElements.Select(e => e.CloneNode(true)).ToList();
            body.RemoveAllChildren();
            for (var i = 0; i < records.Count; i++)
            {
                var copy = content.Select(e => e.CloneNode(true)).ToList();
                foreach (var element in copy) Fill(element, records[i]);
                if (i > 0)
                {
                    StartOnNewPage(copy);
                    RestartLists(copy, main);
                }
                foreach (var element in copy) body.Append(element);
            }
            if (section is not null) body.Append(section);
            main.Document.Save();
        }
        return ms.ToArray();
    }

    /// <summary>Un documento para un solo registro.</summary>
    public static byte[] Single(WriterDocumentModel template, IReadOnlyDictionary<string, string> record) => Combine(template, new[] { record });

    /// <summary>Campos del documento que no están en la lista.</summary>
    public static IReadOnlyList<string> MissingFields(WriterDocumentModel template, MergeData data) =>
        WriterDocumentModel.AllInlines(template.Document.Blocks).OfType<System.Windows.Documents.Run>().Select(r => r.Tag).OfType<MergeField>()
            .Select(f => f.Name).Distinct(StringComparer.OrdinalIgnoreCase).Where(n => !data.Fields.Contains(n, StringComparer.OrdinalIgnoreCase)).ToList();

    private static void Fill(OpenXmlElement element, IReadOnlyDictionary<string, string> record)
    {
        foreach (var field in element.Descendants<W.SimpleField>().ToList())
        {
            if (FieldCode.Parse(field.Instruction?.Value ?? "") is not MergeField merge) continue;
            var run = field.GetFirstChild<W.Run>();
            var format = run?.RunProperties?.CloneNode(true);
            var filled = new W.Run();
            if (format is not null) filled.Append(format);
            var lines = (record.GetValueOrDefault(merge.Name) ?? "").Replace("\r", "").Split('\n');
            for (var i = 0; i < lines.Length; i++)
            {
                if (i > 0) filled.Append(new W.Break());
                filled.Append(new W.Text(lines[i]) { Space = SpaceProcessingModeValues.Preserve });
            }
            field.Parent!.ReplaceChild(filled, field);
        }
    }

    private static void StartOnNewPage(List<OpenXmlElement> copy)
    {
        if (copy.FirstOrDefault() is W.Paragraph first)
        {
            var properties = first.ParagraphProperties ??= new W.ParagraphProperties();
            properties.PageBreakBefore = new W.PageBreakBefore();
        }
        else copy.Insert(0, new W.Paragraph(new W.Run(new W.Break { Type = W.BreakValues.Page })));
    }

    /// <summary>Cada copia empieza sus listas numeradas en 1, no donde acabó la anterior.</summary>
    private static void RestartLists(List<OpenXmlElement> copy, MainDocumentPart main)
    {
        var numbering = main.NumberingDefinitionsPart?.Numbering;
        if (numbering is null) return;
        var renamed = new Dictionary<int, int>();
        foreach (var id in copy.SelectMany(e => e.Descendants<W.NumberingId>()))
        {
            if (id.Val?.Value is not { } old) continue;
            if (!renamed.TryGetValue(old, out var fresh))
            {
                var source = numbering.Elements<W.NumberingInstance>().FirstOrDefault(n => n.NumberID?.Value == old);
                if (source?.AbstractNumId?.Val?.Value is not { } abstractId) continue;
                var start = numbering.Elements<W.AbstractNum>().FirstOrDefault(a => a.AbstractNumberId?.Value == abstractId)?.Elements<W.Level>().FirstOrDefault()?.StartNumberingValue?.Val?.Value ?? 1;
                fresh = numbering.Elements<W.NumberingInstance>().Max(n => n.NumberID?.Value ?? 0) + 1;
                numbering.Append(new W.NumberingInstance(new W.AbstractNumId { Val = abstractId },
                    new W.LevelOverride(new W.StartOverrideNumberingValue { Val = start }) { LevelIndex = 0 }) { NumberID = fresh });
                renamed[old] = fresh;
            }
            id.Val = fresh;
        }
    }
}
