using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using NovaOffice.Writer.Model;

namespace NovaOffice.Writer.IO;

/// <summary>Fuentes bibliográficas en el formato de Word (customXml con el esquema «bibliography»).</summary>
internal static class BibliographyPart
{
    private static readonly XNamespace B = "http://schemas.openxmlformats.org/officeDocument/2006/bibliography";
    private static readonly XNamespace Ds = "http://schemas.openxmlformats.org/officeDocument/2006/customXml";

    public static void Write(MainDocumentPart main, IReadOnlyList<BibliographySource> sources)
    {
        if (sources.Count == 0) return;
        var part = main.AddCustomXmlPart(CustomXmlPartType.CustomXml);
        XElement? Text(string name, string value) => value.Trim().Length == 0 ? null : new XElement(B + name, value.Trim());
        var root = new XElement(B + "Sources", new XAttribute(XNamespace.Xmlns + "b", B.NamespaceName), new XAttribute("SelectedStyle", @"\APASixthEditionOfficeOnline.xsl"),
            new XAttribute("StyleName", "APA"),
            sources.Select(s => new XElement(B + "Source",
                new XElement(B + "Tag", s.Key),
                new XElement(B + "SourceType", s.Kind switch { SourceKind.Article => "JournalArticle", SourceKind.Website => "InternetSite", SourceKind.Report => "Report", _ => "Book" }),
                s.People.Count == 0 ? null : new XElement(B + "Author", new XElement(B + "Author", new XElement(B + "NameList",
                    s.People.Select(p => new XElement(B + "Person", new XElement(B + "Last", p.Last), Text("First", p.First)))))),
                Text("Title", s.Title), Text("Year", s.Year), Text("City", s.City),
                Text(s.Kind switch { SourceKind.Article => "JournalName", SourceKind.Website => "InternetSiteTitle", _ => "Publisher" }, s.Publisher),
                Text("URL", s.Url))));
        using (var stream = part.GetStream(FileMode.Create)) new XDocument(root).Save(stream);

        var properties = part.AddNewPart<CustomXmlPropertiesPart>();
        using var target = properties.GetStream(FileMode.Create);
        new XDocument(new XElement(Ds + "datastoreItem", new XAttribute(XNamespace.Xmlns + "ds", Ds.NamespaceName),
            new XAttribute(Ds + "itemID", Guid.NewGuid().ToString("B").ToUpperInvariant()),
            new XElement(Ds + "schemaRefs", new XElement(Ds + "schemaRef", new XAttribute(Ds + "uri", B.NamespaceName))))).Save(target);
    }

    public static IEnumerable<BibliographySource> Read(MainDocumentPart main)
    {
        foreach (var part in main.CustomXmlParts)
        {
            XDocument document;
            try
            {
                using var stream = part.GetStream();
                document = XDocument.Load(stream);
            }
            catch (XmlException) { continue; }
            if (document.Root?.Name != B + "Sources") continue;
            foreach (var s in document.Root.Elements(B + "Source"))
            {
                string Get(string name) => s.Element(B + name)?.Value.Trim() ?? "";
                if (Get("Tag").Length == 0) continue;
                var names = s.Element(B + "Author")?.Element(B + "Author");
                var authors = names?.Element(B + "Corporate")?.Value
                    ?? string.Join("; ", (names?.Descendants(B + "Person") ?? Enumerable.Empty<XElement>()).Select(p =>
                        string.Join(", ", new[] { p.Element(B + "Last")?.Value, string.Join(" ", new[] { p.Element(B + "First")?.Value, p.Element(B + "Middle")?.Value }.Where(x => !string.IsNullOrEmpty(x))) }.Where(x => !string.IsNullOrEmpty(x)))));
                var kind = Get("SourceType") switch
                {
                    "JournalArticle" or "ArticleInAPeriodical" or "ConferenceProceedings" => SourceKind.Article,
                    "InternetSite" or "DocumentFromInternetSite" => SourceKind.Website,
                    "Report" => SourceKind.Report,
                    _ => SourceKind.Book,
                };
                var publisher = new[] { "Publisher", "JournalName", "PeriodicalTitle", "InternetSiteTitle", "Institution" }.Select(Get).FirstOrDefault(v => v.Length > 0) ?? "";
                yield return new BibliographySource(Get("Tag"), kind, authors, Get("Title"), Get("Year"), publisher, Get("City"), Get("URL"));
            }
        }
    }
}
