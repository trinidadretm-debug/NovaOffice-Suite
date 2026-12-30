using System.IO.Compression;
using System.Text;

namespace NovaOffice.Tests.Shared;

/// <summary>Documentos escritos a mano con el XML que produce otro programa, no NovaOffice.</summary>
internal static class ForeignFile
{
    public static readonly byte[] Png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==");

    public static byte[] Zip(params (string Name, object Data)[] parts)
    {
        using var ms = new MemoryStream();
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, true))
            foreach (var (name, data) in parts)
            {
                using var s = zip.CreateEntry(name).Open();
                s.Write(data as byte[] ?? Encoding.UTF8.GetBytes((string)data));
            }
        return ms.ToArray();
    }

    private const string Namespaces =
        "xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" " +
        "xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" " +
        "xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\" xmlns:number=\"urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0\" xmlns:presentation=\"urn:oasis:names:tc:opendocument:xmlns:presentation:1.0\" " +
        "xmlns:xlink=\"http://www.w3.org/1999/xlink\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" office:version=\"1.3\"";

    /// <param name="type">text, spreadsheet o presentation.</param>
    public static byte[] Odf(string type, string automatic, string body, string styles = "", string page = "") => Zip(
        ("mimetype", "application/vnd.oasis.opendocument." + type),
        ("content.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document-content {Namespaces}><office:automatic-styles>{automatic}</office:automatic-styles><office:body><office:{type}>{body}</office:{type}></office:body></office:document-content>"),
        ("styles.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document-styles {Namespaces}><office:styles>{styles}</office:styles>{page}</office:document-styles>"),
        ("meta.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document-meta {Namespaces}><office:meta><dc:title>Muestra</dc:title><dc:creator>Prueba</dc:creator></office:meta></office:document-meta>"),
        ("Pictures/a.png", Png));

    public static byte[] Odt() => Odf("text",
        """
        <style:style style:name="P1" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:text-align="center" fo:margin-left="1in"/><style:text-properties fo:font-size="14pt"/></style:style>
        <style:style style:name="T1" style:family="text"><style:text-properties fo:font-weight="bold" fo:color="#c00000"/></style:style>
        <style:style style:name="Co1" style:family="table-column"><style:table-column-properties style:column-width="2in"/></style:style>
        <text:list-style style:name="L1"><text:list-level-style-number text:level="1" style:num-format="1" text:start-value="3"/><text:list-level-style-bullet text:level="2" text:bullet-char="•"/></text:list-style>
        """,
        """
        <text:h text:style-name="Heading_20_1" text:outline-level="1">Capítulo   uno</text:h>
        <text:p text:style-name="P1">Hola <text:span text:style-name="T1">mundo</text:span><text:s text:c="3"/>fin<text:note text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body><text:p>La nota</text:p></text:note-body></text:note></text:p>
        <text:p><text:a xlink:href="https://example.org/">enlace</text:a><draw:frame svg:width="1in" svg:height="0.5in"><draw:image xlink:href="Pictures/a.png"/></draw:frame></text:p>
        <text:list text:style-name="L1"><text:list-item><text:p>Primero</text:p><text:list><text:list-item><text:p>Dentro</text:p></text:list-item></text:list></text:list-item><text:list-item><text:p>Segundo</text:p></text:list-item></text:list>
        <table:table><table:table-column table:style-name="Co1" table:number-columns-repeated="2"/>
          <table:table-row><table:table-cell table:number-columns-spanned="2"><text:p>Ancha</text:p></table:table-cell><table:covered-table-cell/></table:table-row>
          <table:table-row><table:table-cell><text:p>A</text:p></table:table-cell><table:table-cell><text:p>B</text:p></table:table-cell></table:table-row></table:table>
        """,
        """<style:style style:name="Standard" style:family="paragraph"/><style:style style:name="Heading_20_1" style:family="paragraph" style:parent-style-name="Standard"/>""",
        """
        <office:automatic-styles><style:page-layout style:name="pm1"><style:page-layout-properties fo:page-width="29.7cm" fo:page-height="21cm" fo:margin-left="2.54cm" fo:margin-right="2.54cm" fo:margin-top="1in" fo:margin-bottom="1in"/></style:page-layout></office:automatic-styles>
        <office:master-styles><style:master-page style:name="Standard" style:page-layout-name="pm1"><style:header><text:p>Encabezado</text:p></style:header><style:footer><text:p>Página <text:page-number>1</text:page-number></text:p></style:footer></style:master-page></office:master-styles>
        """);

    public static byte[] Ods() => Odf("spreadsheet",
        """
        <number:number-style style:name="N1"><number:number number:decimal-places="2" number:min-integer-digits="1" number:grouping="true"/></number:number-style>
        <style:style style:name="ce1" style:family="table-cell" style:data-style-name="N1"><style:table-cell-properties fo:background-color="#ffff00" fo:border="0.06pt solid #ff0000"/><style:text-properties fo:font-weight="bold"/></style:style>
        <style:style style:name="co1" style:family="table-column"><style:table-column-properties style:column-width="2in"/></style:style>
        """,
        """
        <table:table table:name="Datos"><table:table-column table:style-name="co1"/><table:table-column table:number-columns-repeated="16383"/>
          <table:table-row><table:table-cell table:style-name="ce1" office:value-type="float" office:value="1234.5"><text:p>1.234,50</text:p></table:table-cell><table:table-cell office:value-type="string" table:number-columns-repeated="2"><text:p>uno</text:p><text:p>dos</text:p></table:table-cell><table:table-cell office:value-type="date" office:date-value="2024-02-29"><text:p>29/02/24</text:p></table:table-cell></table:table-row>
          <table:table-row table:number-rows-repeated="2"><table:table-cell table:number-columns-repeated="16384"/></table:table-row>
          <table:table-row><table:table-cell table:formula="of:=SUM([.A1:.A3];[$'Otra hoja'.B1])*2" office:value-type="float" office:value="0"/><table:table-cell table:formula="of:=IF([.A1]&gt;1;&quot;a;[b]&quot;;&quot;no&quot;)" office:value-type="string"/><table:table-cell table:formula="of:=ORG.LIBREOFFICE.INVENTADA([.A1])" office:value-type="float" office:value="7"/><table:table-cell table:number-columns-spanned="2" table:number-rows-spanned="2" office:value-type="percentage" office:value="0.5"/></table:table-row>
          <table:table-row table:number-rows-repeated="1048572"><table:table-cell table:number-columns-repeated="16384"/></table:table-row></table:table>
        <table:table table:name="Otra hoja"><table:table-row><table:table-cell/><table:table-cell office:value-type="float" office:value="10"/></table:table-row></table:table>
        """);

    public static byte[] Odp() => Odf("presentation",
        """
        <style:style style:name="gr1" style:family="graphic"><style:graphic-properties draw:fill="solid" draw:fill-color="#00aa00" draw:stroke="none"/></style:style>
        <style:style style:name="dp1" style:family="drawing-page"><style:drawing-page-properties draw:fill="solid" draw:fill-color="#112233"/></style:style>
        <style:style style:name="T1" style:family="text"><style:text-properties fo:font-size="40pt" fo:font-weight="bold"/></style:style>
        """,
        """
        <draw:page draw:name="p1" draw:style-name="dp1" draw:master-page-name="M">
          <draw:frame presentation:class="title" svg:x="1in" svg:y="0.5in" svg:width="8in" svg:height="1in"><draw:text-box><text:p><text:span text:style-name="T1">El título</text:span></text:p></draw:text-box></draw:frame>
          <draw:frame presentation:class="outline" svg:x="1in" svg:y="2in" svg:width="8in" svg:height="3in"><draw:text-box><text:list><text:list-item><text:p>Uno</text:p><text:list><text:list-item><text:p>Uno punto uno</text:p></text:list-item></text:list></text:list-item></text:list></draw:text-box></draw:frame>
          <draw:custom-shape draw:style-name="gr1" svg:width="2in" svg:height="1in" draw:transform="rotate (1.5707963267949) translate (3in 4in)"><text:p>Forma</text:p><draw:enhanced-geometry draw:type="ellipse"/></draw:custom-shape>
          <draw:frame svg:x="0in" svg:y="0in" svg:width="1in" svg:height="1in"><draw:image xlink:href="Pictures/a.png"/></draw:frame>
          <draw:frame svg:x="1in" svg:y="5in" svg:width="4in" svg:height="1in"><table:table><table:table-column table:number-columns-repeated="2"/><table:table-row><table:table-cell><text:p>c1</text:p></table:table-cell><table:table-cell><text:p>c2</text:p></table:table-cell></table:table-row></table:table></draw:frame>
          <presentation:notes><draw:frame presentation:class="notes"><draw:text-box><text:p>Para el orador</text:p></draw:text-box></draw:frame></presentation:notes>
        </draw:page>
        """, "",
        """
        <office:automatic-styles><style:page-layout style:name="PM"><style:page-layout-properties fo:page-width="10in" fo:page-height="7.5in"/></style:page-layout></office:automatic-styles>
        <office:master-styles><style:master-page style:name="M" style:page-layout-name="PM"/></office:master-styles>
        """);
}
