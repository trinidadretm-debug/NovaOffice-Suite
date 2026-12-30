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

    // ─────────────────────────────── Microsoft Office ───────────────────────────────

    private const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string Office = "application/vnd.openxmlformats-officedocument.";
    private const string Main = "http://schemas.openxmlformats.org/drawingml/2006/main";

    private static string Types(params (string Part, string Type)[] parts) =>
        "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Default Extension=\"png\" ContentType=\"image/png\"/>"
        + string.Concat(parts.Select(p => $"<Override PartName=\"/{p.Part}\" ContentType=\"{Office}{p.Type}+xml\"/>")) + "</Types>";

    private static string Rels(params (string Id, string Type, string Target)[] rels) =>
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" + string.Concat(rels.Select(r => $"<Relationship Id=\"{r.Id}\" Type=\"{Rel}/{r.Type}\" Target=\"{r.Target}\"/>")) + "</Relationships>";

    private const string Theme = $"""<a:theme xmlns:a="{Main}" name="Office"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="6350"/><a:ln w="12700"/><a:ln w="19050"/></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>""";

    /// <summary>Como lo escribe Word en español: estilos con identificador traducido, rsid, proofErr, sdt, corrector y texto partido.</summary>
    public static byte[] Docx() => Zip(
        ("[Content_Types].xml", Types(("word/document.xml", "wordprocessingml.document.main"), ("word/styles.xml", "wordprocessingml.styles"), ("word/numbering.xml", "wordprocessingml.numbering"), ("word/theme/theme1.xml", "theme"))),
        ("_rels/.rels", Rels(("rId1", "officeDocument", "word/document.xml"))),
        ("word/_rels/document.xml.rels", Rels(("rId1", "styles", "styles.xml"), ("rId2", "numbering", "numbering.xml"), ("rId3", "theme", "theme/theme1.xml"))),
        ("word/theme/theme1.xml", Theme),
        ("word/styles.xml", """
        <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi"/><w:sz w:val="22"/><w:lang w:val="es-ES"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
        <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
        <w:style w:type="paragraph" w:styleId="Ttulo1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:keepNext/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:rFonts w:asciiTheme="majorHAnsi"/><w:color w:val="2F5496" w:themeColor="accent1" w:themeShade="BF"/><w:sz w:val="32"/></w:rPr></w:style>
        <w:style w:type="paragraph" w:styleId="Prrafodelista"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="720"/></w:pPr></w:style></w:styles>
        """),
        ("word/numbering.xml", """<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>"""),
        ("word/document.xml", """
        <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14"><w:body>
        <w:p w14:paraId="1A2B3C4D" w:rsidR="00A1" w:rsidRDefault="00A1"><w:pPr><w:pStyle w:val="Ttulo1"/></w:pPr><w:bookmarkStart w:id="0" w:name="_Toc1"/><w:r><w:t>Informe</w:t></w:r><w:bookmarkEnd w:id="0"/></w:p>
        <w:p w:rsidR="00A1"><w:r w:rsidRPr="00B2"><w:t xml:space="preserve">Texto </w:t></w:r><w:proofErr w:type="spellStart"/><w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:t>par</w:t></w:r><w:r w:rsidR="00C3"><w:rPr><w:b/></w:rPr><w:t>tido</w:t></w:r><w:proofErr w:type="spellEnd"/><w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent><w:r><w:t xml:space="preserve"> en control</w:t></w:r></w:sdtContent></w:sdt></w:p>
        <w:p><w:pPr><w:pStyle w:val="Prrafodelista"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Punto</w:t></w:r></w:p>
        <w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLook w:val="04A0"/></w:tblPr><w:tblGrid><w:gridCol w:w="4247"/><w:gridCol w:w="4247"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="8494" w:type="dxa"/><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>Cabecera</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:tcPr><w:tcW w:w="4247" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="4247" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>y</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
        <w:p/><w:sectPr w:rsidR="00A1"><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1701" w:bottom="1417" w:left="1701" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>
        """));

    /// <summary>Como lo escribe Excel: cadenas compartidas con formato, fórmulas compartidas, _xlfn, fechas y autofiltro.</summary>
    public static byte[] Xlsx() => Zip(
        ("[Content_Types].xml", Types(("xl/workbook.xml", "spreadsheetml.sheet.main"), ("xl/worksheets/sheet1.xml", "spreadsheetml.worksheet"), ("xl/styles.xml", "spreadsheetml.styles"), ("xl/sharedStrings.xml", "spreadsheetml.sharedStrings"), ("xl/theme/theme1.xml", "theme"))),
        ("_rels/.rels", Rels(("rId1", "officeDocument", "xl/workbook.xml"))),
        ("xl/_rels/workbook.xml.rels", Rels(("rId1", "worksheet", "worksheets/sheet1.xml"), ("rId2", "styles", "styles.xml"), ("rId3", "sharedStrings", "sharedStrings.xml"), ("rId4", "theme", "theme/theme1.xml"))),
        ("xl/theme/theme1.xml", Theme),
        ("xl/workbook.xml", $"""<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="{Rel}"><fileVersion appName="xl" lastEdited="7"/><workbookPr defaultThemeVersion="166925"/><bookViews><workbookView activeTab="0"/></bookViews><sheets><sheet name="Año 2024" sheetId="4" r:id="rId1"/></sheets><definedNames><definedName name="Tasa">'Año 2024'!$B$1</definedName></definedNames><calcPr calcId="191029"/></workbook>"""),
        ("xl/sharedStrings.xml", """<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="2"><si><t>Tasa</t></si><si><r><t xml:space="preserve">Con </t></r><r><rPr><b/><sz val="11"/></rPr><t>formato</t></r></si></sst>"""),
        ("xl/styles.xml", """<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0.00\ &quot;€&quot;"/></numFmts><fonts count="2"><font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font><font><b/><sz val="11"/><color rgb="FFFF0000"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="164" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="9" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>"""),
        ("xl/worksheets/sheet1.xml", """
        <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:D4"/><sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols><col min="1" max="1" width="20.7109375" customWidth="1"/></cols><sheetData>
        <row r="1" spans="1:4"><c r="A1" t="s"><v>0</v></c><c r="B1" s="3"><v>0.21</v></c><c r="C1" t="s"><v>1</v></c><c r="D1" s="2"><v>45351</v></c></row>
        <row r="2"><c r="A2" s="1"><v>100</v></c><c r="B2" s="1"><f t="shared" ref="B2:B4" si="0">A2*(1+Tasa)</f><v>121</v></c></row>
        <row r="3"><c r="A3" s="1"><v>200</v></c><c r="B3" s="1"><f t="shared" si="0"/><v>242</v></c><c r="C3" t="b"><v>1</v></c><c r="E3"><f t="shared" ref="E3:E4" si="1">_xlfn._xlws.OTRA.NUEVA(A3)</f><v>5</v></c></row>
        <row r="4"><c r="A4" s="1"><v>300</v></c><c r="B4" s="1"><f t="shared" si="0"/><v>363</v></c><c r="C4"><f>_xlfn.FUNCION.NUEVA(A4)</f><v>99</v></c><c r="D4"><f>IFERROR(SUM(B2:B4)/0,-1)</f><v>-1</v></c><c r="E4"><f t="shared" si="1"/><v>6</v></c></row>
        </sheetData><autoFilter ref="A1:B4"/><mergeCells count="1"><mergeCell ref="C2:D2"/></mergeCells><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>
        """));

    /// <summary>Como lo escribe PowerPoint: posiciones y tamaños heredados del diseño y del patrón, y texto con autoajuste.</summary>
    public static byte[] Pptx()
    {
        const string ns = $"xmlns:a=\"{Main}\" xmlns:r=\"{Rel}\" xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\"";
        const string tree = "<p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>";
        static string Shape(int id, string ph, string spPr, string text) =>
            $"<p:sp><p:nvSpPr><p:cNvPr id=\"{id}\" name=\"Marcador {id}\"/><p:cNvSpPr><a:spLocks noGrp=\"1\"/></p:cNvSpPr><p:nvPr><p:ph {ph}/></p:nvPr></p:nvSpPr><p:spPr>{spPr}</p:spPr><p:txBody><a:bodyPr><a:normAutofit/></a:bodyPr><a:lstStyle/>{text}</p:txBody></p:sp>";
        const string title = "<a:xfrm><a:off x=\"838200\" y=\"365125\"/><a:ext cx=\"10515600\" cy=\"1325563\"/></a:xfrm>";
        const string body = "<a:xfrm><a:off x=\"838200\" y=\"1825625\"/><a:ext cx=\"10515600\" cy=\"4351338\"/></a:xfrm>";
        const string empty = "<a:p><a:endParaRPr lang=\"es-ES\"/></a:p>";
        return Zip(
            ("[Content_Types].xml", Types(("ppt/presentation.xml", "presentationml.presentation.main"), ("ppt/slides/slide1.xml", "presentationml.slide"), ("ppt/slideLayouts/slideLayout1.xml", "presentationml.slideLayout"), ("ppt/slideMasters/slideMaster1.xml", "presentationml.slideMaster"), ("ppt/theme/theme1.xml", "theme"))),
            ("_rels/.rels", Rels(("rId1", "officeDocument", "ppt/presentation.xml"))),
            ("ppt/_rels/presentation.xml.rels", Rels(("rId1", "slideMaster", "slideMasters/slideMaster1.xml"), ("rId2", "slide", "slides/slide1.xml"), ("rId3", "theme", "theme/theme1.xml"))),
            ("ppt/theme/theme1.xml", Theme),
            ("ppt/presentation.xml", $"<p:presentation {ns}><p:sldMasterIdLst><p:sldMasterId id=\"2147483648\" r:id=\"rId1\"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id=\"256\" r:id=\"rId2\"/></p:sldIdLst><p:sldSz cx=\"12192000\" cy=\"6858000\"/><p:notesSz cx=\"6858000\" cy=\"9144000\"/></p:presentation>"),
            ("ppt/slideMasters/_rels/slideMaster1.xml.rels", Rels(("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"), ("rId2", "theme", "../theme/theme1.xml"))),
            ("ppt/slideMasters/slideMaster1.xml", $"<p:sldMaster {ns}><p:cSld><p:bg><p:bgRef idx=\"1001\"><a:schemeClr val=\"bg1\"/></p:bgRef></p:bg><p:spTree>{tree}{Shape(2, "type=\"title\"", title, empty)}{Shape(3, "type=\"body\" idx=\"1\"", body, empty)}</p:spTree></p:cSld><p:clrMap bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"/><p:sldLayoutIdLst><p:sldLayoutId id=\"2147483649\" r:id=\"rId1\"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz=\"4400\"/></a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr marL=\"228600\" indent=\"-228600\"><a:buChar char=\"•\"/><a:defRPr sz=\"2800\"/></a:lvl1pPr></p:bodyStyle><p:otherStyle/></p:txStyles></p:sldMaster>"),
            ("ppt/slideLayouts/_rels/slideLayout1.xml.rels", Rels(("rId1", "slideMaster", "../slideMasters/slideMaster1.xml"))),
            ("ppt/slideLayouts/slideLayout1.xml", $"<p:sldLayout {ns} type=\"obj\" preserve=\"1\"><p:cSld name=\"Título y objetos\"><p:spTree>{tree}{Shape(2, "type=\"title\"", "", empty)}{Shape(3, "idx=\"1\"", "", empty)}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>"),
            ("ppt/slides/_rels/slide1.xml.rels", Rels(("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"))),
            ("ppt/slides/slide1.xml", $"<p:sld {ns}><p:cSld><p:spTree>{tree}{Shape(2, "type=\"title\"", "", "<a:p><a:r><a:rPr lang=\"es-ES\" dirty=\"0\"/><a:t>Ventas </a:t></a:r><a:r><a:rPr lang=\"es-ES\" b=\"1\"/><a:t>2024</a:t></a:r></a:p>")}{Shape(3, "idx=\"1\"", "", "<a:p><a:r><a:rPr lang=\"es-ES\"/><a:t>Norte</a:t></a:r></a:p><a:p><a:pPr lvl=\"1\"/><a:r><a:rPr lang=\"es-ES\"><a:solidFill><a:srgbClr val=\"C00000\"/></a:solidFill></a:rPr><a:t>Sur</a:t></a:r></a:p>")}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>"));
    }
}
