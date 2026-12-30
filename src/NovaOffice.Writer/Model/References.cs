using System.Text.RegularExpressions;

namespace NovaOffice.Writer.Model;

/// <summary>Campo de combinación de correspondencia (Run.Tag). El texto del Run es «Nombre».</summary>
public sealed record MergeField(string Name)
{
    public string Display => $"«{Name}»";
    public string Instruction => $" MERGEFIELD \"{Name.Replace("\"", "")}\" ";
}

/// <summary>Cita de una fuente (Run.Tag). El texto del Run es la cita ya escrita: (Pérez, 2024).</summary>
public sealed record CitationReference(string SourceKey)
{
    public string Instruction => $" CITATION {SourceKey} \\l 3082 ";
}

public enum SourceKind { Book, Article, Website, Report }

/// <summary>Fuente bibliográfica. Los autores se escriben «Apellido, Nombre; Apellido, Nombre».</summary>
public sealed record BibliographySource(string Key, SourceKind Kind, string Authors, string Title, string Year,
    string Publisher = "", string City = "", string Url = "")
{
    public IReadOnlyList<(string Last, string First)> People => Authors.Split(';', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries)
        .Select(a => a.Split(',', 2, StringSplitOptions.TrimEntries)).Select(p => (p[0], p.Length > 1 ? p[1] : "")).ToList();

    private string YearText => Year.Trim().Length > 0 ? Year.Trim() : "s. f.";

    /// <summary>Cita en el texto, estilo APA.</summary>
    public string Citation
    {
        get
        {
            var people = People;
            var who = people.Count switch
            {
                0 => Title.Length > 40 ? Title[..40].TrimEnd() + "…" : Title,
                1 => people[0].Last,
                2 => $"{people[0].Last} y {people[1].Last}",
                _ => $"{people[0].Last} et al.",
            };
            return $"({who}, {YearText})";
        }
    }

    /// <summary>Entrada de la bibliografía en tres partes: antes del título, título (cursiva) y después.</summary>
    public (string Before, string Title, string After) Entry
    {
        get
        {
            static string Dot(string text) => text.Length == 0 || text.EndsWith('.') ? text : text + ".";
            var people = People.Select(p => p.First.Length == 0 ? p.Last
                : p.Last + ", " + string.Join(" ", p.First.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(n => char.ToUpper(n[0]) + "."))).ToList();
            var who = people.Count switch
            {
                0 => "",
                1 => people[0],
                _ => string.Join(", ", people.Take(people.Count - 1)) + " y " + people[^1],
            };
            var before = who.Length == 0 ? "" : $"{Dot(who)} ({YearText}). ";
            var after = who.Length == 0 ? $" ({YearText})." : ".";
            var place = Kind == SourceKind.Article ? Publisher : string.Join(": ", new[] { City, Publisher }.Where(s => s.Trim().Length > 0));
            if (place.Trim().Length > 0) after += " " + Dot(place.Trim());
            if (Url.Trim().Length > 0) after += " Obtenido de " + Url.Trim();
            return (before, Title, after);
        }
    }

    /// <summary>Clave corta y única, al estilo de Word: PérA24.</summary>
    public static string MakeKey(string authors, string title, string year, IEnumerable<string> existing)
    {
        var letters = Regex.Replace(authors.Length > 0 ? authors : title, @"[^\p{L}]", "");
        var root = (letters.Length > 3 ? letters[..3] : letters.Length == 0 ? "Fte" : letters) + Regex.Match(year, @"\d{2}$").Value;
        var used = existing.ToHashSet(StringComparer.OrdinalIgnoreCase);
        var key = root;
        for (var i = 1; used.Contains(key); i++) key = root + "_" + i;
        return key;
    }
}

/// <summary>Reconoce las instrucciones de los campos de Word que NovaWriter entiende.</summary>
public static partial class FieldCode
{
    public static object? Parse(string instruction)
    {
        var m = Pattern().Match(instruction);
        if (!m.Success) return null;
        var name = m.Groups["q"].Success ? m.Groups["q"].Value : m.Groups["n"].Value;
        return m.Groups["f"].Value.Equals("MERGEFIELD", StringComparison.OrdinalIgnoreCase) ? new MergeField(name) : new CitationReference(name);
    }

    [GeneratedRegex("""^\s*(?<f>MERGEFIELD|CITATION)\s+(?:"(?<q>[^"]+)"|(?<n>[^\s\\"]+))""", RegexOptions.IgnoreCase)]
    private static partial Regex Pattern();
}
