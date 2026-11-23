using System.Text;
using System.Windows;
using System.Windows.Documents;
using NovaOffice.Writer.Model;

namespace NovaOffice.Writer.IO;

/// <summary>Texto plano (.txt) y texto enriquecido (.rtf).</summary>
public static class PlainFormats
{
    public static WriterDocumentModel ReadText(byte[] bytes)
    {
        var text = Decode(bytes);
        var model = new WriterDocumentModel();
        foreach (var line in text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n'))
            model.Document.Blocks.Add(model.NewParagraph(StyleSet.NormalId, line));
        if (model.Document.Blocks.Count == 0) model.Document.Blocks.Add(model.NewParagraph(StyleSet.NormalId));
        return model;
    }

    /// <summary>UTF-8 (con o sin BOM), UTF-16 con BOM, o Windows-1252 si el UTF-8 no es válido.</summary>
    public static string Decode(byte[] bytes)
    {
        if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE) return Encoding.Unicode.GetString(bytes, 2, bytes.Length - 2);
        if (bytes.Length >= 2 && bytes[0] == 0xFE && bytes[1] == 0xFF) return Encoding.BigEndianUnicode.GetString(bytes, 2, bytes.Length - 2);
        var offset = bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF ? 3 : 0;
        try
        {
            return new UTF8Encoding(false, throwOnInvalidBytes: true).GetString(bytes, offset, bytes.Length - offset);
        }
        catch (DecoderFallbackException)
        {
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
            return Encoding.GetEncoding(1252).GetString(bytes);
        }
    }

    public static byte[] WriteText(WriterDocumentModel model)
    {
        var lines = new List<string>();
        foreach (var block in model.Document.Blocks) CollectText(block, lines);
        return new UTF8Encoding(true).GetPreamble().Concat(Encoding.UTF8.GetBytes(string.Join("\r\n", lines))).ToArray();
    }

    private static void CollectText(Block block, List<string> lines)
    {
        switch (block)
        {
            case Paragraph p:
                lines.Add(Editing.ParagraphTextMap.Build(p, skipDeletedChanges: true).Text.Replace("￼", "").Replace('\n', ' '));
                break;
            case List l:
                var index = l.StartIndex;
                foreach (var item in l.ListItems)
                {
                    var prefix = l.MarkerStyle is TextMarkerStyle.Decimal ? $"{index++}. " : "• ";
                    var itemLines = new List<string>();
                    foreach (var child in item.Blocks) CollectText(child, itemLines);
                    for (var i = 0; i < itemLines.Count; i++) lines.Add((i == 0 ? prefix : "   ") + itemLines[i]);
                }
                break;
            case Table t:
                foreach (var row in t.RowGroups.SelectMany(g => g.Rows))
                    lines.Add(string.Join("\t", row.Cells.Select(c =>
                    {
                        var cellLines = new List<string>();
                        foreach (var child in c.Blocks) CollectText(child, cellLines);
                        return string.Join(" ", cellLines);
                    })));
                break;
            case Section s:
                foreach (var child in s.Blocks) CollectText(child, lines);
                break;
        }
    }

    public static WriterDocumentModel ReadRtf(byte[] bytes)
    {
        var model = new WriterDocumentModel();
        var range = new TextRange(model.Document.ContentStart, model.Document.ContentEnd);
        using (var ms = new MemoryStream(bytes)) range.Load(ms, DataFormats.Rtf);
        model.ApplyDocumentDefaults();
        foreach (var p in WriterDocumentModel.AllParagraphs(model.Document.Blocks))
            WriterProps.SetStyleId(p, StyleSet.NormalId);
        return model;
    }

    public static byte[] WriteRtf(WriterDocumentModel model)
    {
        var range = new TextRange(model.Document.ContentStart, model.Document.ContentEnd);
        using var ms = new MemoryStream();
        range.Save(ms, DataFormats.Rtf);
        return ms.ToArray();
    }
}
