using System.Windows;
using System.Windows.Documents;
using System.Windows.Media;
using NovaOffice.Writer.Model;

namespace NovaOffice.Writer.Templates;

/// <summary>Plantillas integradas de NovaWriter (currículum, carta, contrato).</summary>
public static class WriterTemplates
{
    public static WriterDocumentModel Create(string templateId) => templateId switch
    {
        "writer.curriculum" => Curriculum(),
        "writer.carta" => Letter(),
        "writer.contrato" => Contract(),
        _ => WriterDocumentModel.CreateBlank(),
    };

    private static Paragraph P(WriterDocumentModel m, string style, string text, bool bold = false, TextAlignment? align = null)
    {
        var p = m.NewParagraph(style);
        var run = new Run(text);
        if (bold) run.FontWeight = FontWeights.Bold;
        p.Inlines.Add(run);
        if (align is not null) p.TextAlignment = align.Value;
        m.Document.Blocks.Add(p);
        return p;
    }

    private static Paragraph LabelValue(WriterDocumentModel m, string label, string value)
    {
        var p = m.NewParagraph(StyleSet.NormalId);
        p.Inlines.Add(new Run(label) { FontWeight = FontWeights.Bold });
        p.Inlines.Add(new Run(value));
        m.Document.Blocks.Add(p);
        return p;
    }

    private static void Bullets(WriterDocumentModel m, params string[] items)
    {
        var list = new List { MarkerStyle = TextMarkerStyle.Disc };
        foreach (var item in items) list.ListItems.Add(new ListItem(m.NewParagraph(StyleSet.NormalId, item)));
        m.Document.Blocks.Add(list);
    }

    private static WriterDocumentModel Curriculum()
    {
        var m = new WriterDocumentModel { Title = "Currículum" };
        m.PageSetup.MarginTop = m.PageSetup.MarginBottom = 72;
        P(m, StyleSet.TitleId, "[Tu nombre completo]");
        var contact = P(m, StyleSet.NormalId, "[Ciudad, provincia] · [teléfono] · [correo electrónico] · [perfil profesional en línea]");
        contact.Foreground = Brushes.DimGray;

        P(m, StyleSet.Heading1Id, "Perfil profesional");
        P(m, StyleSet.NormalId, "Describe en tres o cuatro líneas quién eres, qué sabes hacer y qué buscas. Destaca los logros que te diferencian.");

        P(m, StyleSet.Heading1Id, "Experiencia laboral");
        P(m, StyleSet.Heading2Id, "[Puesto] — [Empresa]");
        P(m, StyleSet.NormalId, "[Mes año] – [Mes año o Actualidad]").FontStyle = FontStyles.Italic;
        Bullets(m, "Logro medible: por ejemplo, «reduje el tiempo de reparación en un 30 %».",
            "Responsabilidad principal del puesto.", "Herramientas o equipos que manejabas.");
        P(m, StyleSet.Heading2Id, "[Puesto anterior] — [Empresa]");
        P(m, StyleSet.NormalId, "[Mes año] – [Mes año]").FontStyle = FontStyles.Italic;
        Bullets(m, "Logro o responsabilidad destacada.", "Otro logro con cifras si es posible.");

        P(m, StyleSet.Heading1Id, "Formación");
        LabelValue(m, "[Título o certificación] · ", "[Institución], [año]");
        LabelValue(m, "[Curso técnico] · ", "[Institución], [año]");

        P(m, StyleSet.Heading1Id, "Habilidades");
        Bullets(m, "[Habilidad técnica 1]", "[Habilidad técnica 2]", "Idiomas: español (nativo), inglés ([nivel])");

        P(m, StyleSet.Heading1Id, "Referencias");
        P(m, StyleSet.NormalId, "Disponibles a solicitud.");
        return m;
    }

    private static WriterDocumentModel Letter()
    {
        var m = new WriterDocumentModel { Title = "Carta formal" };
        P(m, StyleSet.NormalId, "[Tu nombre]", bold: true);
        P(m, StyleSet.NormalId, "[Dirección] · [Teléfono] · [Correo]").Foreground = Brushes.DimGray;
        P(m, StyleSet.NormalId, "");
        P(m, StyleSet.NormalId, "[Ciudad], " + DateTime.Now.ToString("d 'de' MMMM 'de' yyyy"), align: TextAlignment.Right);
        P(m, StyleSet.NormalId, "");
        P(m, StyleSet.NormalId, "[Nombre del destinatario]", bold: true);
        P(m, StyleSet.NormalId, "[Cargo]");
        P(m, StyleSet.NormalId, "[Empresa o institución]");
        P(m, StyleSet.NormalId, "[Dirección]");
        P(m, StyleSet.NormalId, "");
        LabelValue(m, "Asunto: ", "[Motivo de la carta]");
        P(m, StyleSet.NormalId, "");
        P(m, StyleSet.NormalId, "Estimado/a [nombre]:");
        P(m, StyleSet.NormalId, "Por medio de la presente me dirijo a usted para [explique el propósito en una o dos oraciones].", align: TextAlignment.Justify);
        P(m, StyleSet.NormalId, "[Desarrolle los detalles: antecedentes, datos importantes, fechas o cifras.]", align: TextAlignment.Justify);
        P(m, StyleSet.NormalId, "[Indique qué espera del destinatario y cómo puede contactarle.]", align: TextAlignment.Justify);
        P(m, StyleSet.NormalId, "Agradeciendo de antemano su atención, se despide atentamente,");
        P(m, StyleSet.NormalId, "");
        P(m, StyleSet.NormalId, "");
        P(m, StyleSet.NormalId, "______________________________");
        P(m, StyleSet.NormalId, "[Tu nombre]", bold: true);
        P(m, StyleSet.NormalId, "[Cargo o cédula]");
        return m;
    }

    private static WriterDocumentModel Contract()
    {
        var m = new WriterDocumentModel { Title = "Contrato de servicios" };
        m.HeaderFooter = new HeaderFooter { FooterText = "Contrato de servicios técnicos", PageNumbers = PageNumberPosition.FooterRight };
        P(m, StyleSet.TitleId, "Contrato de servicio técnico").TextAlignment = TextAlignment.Center;
        P(m, StyleSet.NormalId, "Entre las partes que suscriben, se acuerda lo siguiente:", align: TextAlignment.Justify);

        P(m, StyleSet.Heading1Id, "Primera: Partes");
        P(m, StyleSet.NormalId, "De una parte, [Nombre del proveedor], con cédula/RNC [número], en lo adelante «EL PROVEEDOR»; y de la otra, [Nombre del cliente], con cédula/RNC [número], en lo adelante «EL CLIENTE».", align: TextAlignment.Justify);

        P(m, StyleSet.Heading1Id, "Segunda: Objeto");
        P(m, StyleSet.NormalId, "EL PROVEEDOR se compromete a realizar los siguientes servicios:", align: TextAlignment.Justify);
        var list = new List { MarkerStyle = TextMarkerStyle.Decimal };
        foreach (var item in new[] { "[Descripción del servicio 1]", "[Descripción del servicio 2]", "[Descripción del servicio 3]" })
            list.ListItems.Add(new ListItem(m.NewParagraph(StyleSet.NormalId, item)));
        m.Document.Blocks.Add(list);

        P(m, StyleSet.Heading1Id, "Tercera: Precio y forma de pago");
        P(m, StyleSet.NormalId, "EL CLIENTE pagará la suma de RD$ [monto] (ITBIS incluido), de la siguiente manera: [anticipo, cuotas o pago a la entrega].", align: TextAlignment.Justify);

        P(m, StyleSet.Heading1Id, "Cuarta: Plazo");
        P(m, StyleSet.NormalId, "Los servicios se ejecutarán entre el [fecha de inicio] y el [fecha de entrega], salvo causas de fuerza mayor debidamente justificadas, como cortes prolongados de energía.", align: TextAlignment.Justify);

        P(m, StyleSet.Heading1Id, "Quinta: Garantía");
        P(m, StyleSet.NormalId, "EL PROVEEDOR garantiza los trabajos realizados por un período de [número] días a partir de la entrega.", align: TextAlignment.Justify);

        P(m, StyleSet.Heading1Id, "Sexta: Jurisdicción");
        P(m, StyleSet.NormalId, "Para todo lo no previsto, las partes se remiten al derecho común y a los tribunales de [ciudad].", align: TextAlignment.Justify);

        P(m, StyleSet.NormalId, "Hecho y firmado en dos originales, en [ciudad], a los [día] días del mes de [mes] del año [año].", align: TextAlignment.Justify);

        var table = new Table { Margin = new Thickness(0, 36, 0, 0) };
        table.Columns.Add(new TableColumn());
        table.Columns.Add(new TableColumn());
        var group = new TableRowGroup();
        table.RowGroups.Add(group);
        var row = new TableRow();
        foreach (var who in new[] { "EL PROVEEDOR", "EL CLIENTE" })
        {
            var cell = new TableCell(m.NewParagraph(StyleSet.NormalId, "______________________________"));
            cell.Blocks.Add(m.NewParagraph(StyleSet.NormalId, who));
            ((Paragraph)cell.Blocks.FirstBlock).TextAlignment = TextAlignment.Center;
            ((Paragraph)cell.Blocks.LastBlock).TextAlignment = TextAlignment.Center;
            row.Cells.Add(cell);
        }
        group.Rows.Add(row);
        m.Document.Blocks.Add(table);
        return m;
    }
}
