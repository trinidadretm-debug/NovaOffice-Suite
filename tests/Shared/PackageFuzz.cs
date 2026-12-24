using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;

namespace NovaOffice.Tests.Shared;

/// <summary>
/// Genera variantes dañadas de un archivo de Office: cortado, con bytes cambiados o con valores absurdos
/// en su XML. Abrirlas nunca debe colgar ni cerrar la aplicación: o se abren, o dan un error claro.
/// </summary>
internal static class PackageFuzz
{
    private static readonly string[] BadValues = { "", "abc", "-1", "0", "99999999999", "2000000000", "NaN", "1e400", "#REF!", "A0:ZZZZ99999999" };
    private static readonly Regex Attribute = new("(?<=\\s[\\w:]+=\")[^\"]*(?=\")", RegexOptions.Compiled);

    public static IEnumerable<(string Name, byte[] Bytes)> Variants(byte[] original, int count, int seed = 7)
    {
        var random = new Random(seed);
        yield return ("vacío", Array.Empty<byte>());
        yield return ("texto", Encoding.UTF8.GetBytes("esto no es un documento"));
        yield return ("cortado", original[..(original.Length / 2)]);
        for (var i = 0; i < 10; i++)
        {
            var copy = (byte[])original.Clone();
            for (var k = 0; k < 20; k++) copy[random.Next(copy.Length)] = (byte)random.Next(256);
            yield return ($"bytes {i}", copy);
        }

        var parts = new List<(string Name, byte[] Data)>();
        using (var zip = new ZipArchive(new MemoryStream(original), ZipArchiveMode.Read))
            foreach (var entry in zip.Entries)
            {
                using var s = entry.Open();
                using var ms = new MemoryStream();
                s.CopyTo(ms);
                parts.Add((entry.FullName, ms.ToArray()));
            }
        var xml = parts.Where(p => p.Name.EndsWith(".xml") && !p.Name.StartsWith("[")).ToList();
        for (var i = 0; i < count; i++)
        {
            var target = xml[random.Next(xml.Count)];
            var text = Encoding.UTF8.GetString(target.Data);
            var matches = Attribute.Matches(text);
            if (matches.Count == 0) continue;
            var name = target.Name;
            for (var k = 0; k < 3; k++)
            {
                var m = matches[random.Next(matches.Count)];
                if (m.Value.StartsWith("http") || m.Index + m.Length > text.Length) continue;
                var bad = BadValues[random.Next(BadValues.Length)];
                name += $" [{m.Index}: {m.Value} -> {bad}]";
                // Se reemplaza el valor idéntico completo para no depender de posiciones ya movidas.
                text = text.Replace($"\"{m.Value}\"", $"\"{bad}\"");
            }
            using var ms = new MemoryStream();
            using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, true))
                foreach (var (partName, data) in parts)
                {
                    using var s = zip.CreateEntry(partName, CompressionLevel.Fastest).Open();
                    s.Write(partName == target.Name ? Encoding.UTF8.GetBytes(text) : data);
                }
            yield return ($"{i} {name}", ms.ToArray());
        }
    }

    /// <summary>Ejecuta la lectura de cada variante. Devuelve los fallos: excepción no prevista o demasiado lenta.</summary>
    public static List<string> Run(byte[] original, int count, Action<byte[]> read, double maxSeconds = 5)
    {
        var problems = new List<string>();
        foreach (var (name, bytes) in Variants(original, count))
        {
            var watch = System.Diagnostics.Stopwatch.StartNew();
            try { read(bytes); }
            catch (InvalidDataException) { }
            catch (Exception ex) { problems.Add($"{name}: {ex.GetType().Name} {ex.Message} {ex.StackTrace?.Split('\n').FirstOrDefault(l => l.Contains("NovaOffice"))?.Trim()}"); }
            if (watch.Elapsed.TotalSeconds > maxSeconds) problems.Add($"{name}: tardó {watch.Elapsed.TotalSeconds:0.0} s");
        }
        return problems;
    }
}
