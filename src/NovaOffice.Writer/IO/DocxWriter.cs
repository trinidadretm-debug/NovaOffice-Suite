using System.Globalization;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using NovaOffice.Writer.Editing;
using NovaOffice.Writer.Model;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace NovaOffice.Writer.IO;

/// <summary>
/// Exporta un <see cref="WriterDocumentModel"/> a .docx (Office Open XML) con el Open XML SDK.
/// El resultado se valida en las pruebas con OpenXmlValidator para asegurar compatibilidad con Word.
/// Debe llamarse en el hilo de la interfaz (lee objetos WPF).
/// </summary>
public static partial class DocxWriter
{
    public static byte[] ToBytes(WriterDocumentModel model, bool asTemplate = false)
    {
        using var ms = new MemoryStream();
        Write(model, ms, asTemplate);
        return ms.ToArray();
    }

    public static void Write(WriterDocumentModel model, Stream output, bool asTemplate = false)
    {
        using var buffer = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(buffer,
                   asTemplate ? WordprocessingDocumentType.Template : WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            var body = new W.Body();
            main.Document = new W.Document(body);
            var ctx = new Context(main, model);

            WriteStyles(main, model.Styles);
            foreach (var block in model.Document.Blocks) WriteBlock(block, body, ctx, null, 0);
            if (!body.Elements<W.Paragraph>().Any() && !body.Elements<W.Table>().Any()) body.Append(new W.Paragraph());
            ctx.CloseOpenComments(body);

            ctx.WriteNumbering();
            WriteComments(main, ctx);
            WriteFootnotes(main, model, ctx);
            BibliographyPart.Write(main, model.Sources);
            body.Append(SectionProperties(main, model));

            doc.PackageProperties.Title = model.Title;
            doc.PackageProperties.Creator = model.Author;
            doc.PackageProperties.Modified = DateTime.UtcNow;
            if (doc.PackageProperties.Created is null) doc.PackageProperties.Created = DateTime.UtcNow;
            main.Document.Save();
        }
        buffer.Position = 0;
        buffer.CopyTo(output);
    }

    // ─────────────────────────────── Bloques ───────────────────────────────

    private static void WriteBlock(Block block, OpenXmlElement parent, Context ctx, ListInfo? list, int level)
    {
        switch (block)
        {
            case Paragraph p:
                parent.Append(WriteParagraph(p, ctx, list, level));
                break;
            case List l:
                var info = list ?? ctx.CreateList(l);
                foreach (var item in l.ListItems)
                foreach (var child in item.Blocks)
                    WriteBlock(child, parent, ctx, info, child is List ? level + 1 : level);
                break;
            case Table t:
                parent.Append(WriteTable(t, ctx));
                parent.Append(new W.Paragraph()); // Word exige un párrafo entre tablas consecutivas
                break;
            case Section s when WriterProps.GetIsToc(s):
                parent.Append(WriteToc(s, ctx));
                break;
            case Section s when WriterProps.GetIsBibliography(s) && parent is W.Body:
                parent.Append(WriteBibliography(s, ctx));
                break;
            case Section s:
                foreach (var child in s.Blocks) WriteBlock(child, parent, ctx, list, level);
                break;
            case BlockUIContainer { Child: Image image } when image.Tag is ImageData:
                var para = new W.Paragraph();
                para.Append(ImageRun(image, ctx));
                parent.Append(para);
                break;
        }
    }

    private static W.Paragraph WriteParagraph(Paragraph p, Context ctx, ListInfo? list, int level)
    {
        var styleId = WriterProps.GetStyleId(p);
        var style = ctx.Model.Styles.Get(styleId);
        var props = new W.ParagraphProperties();
        if (styleId != StyleSet.NormalId) props.Append(new W.ParagraphStyleId { Val = styleId });
        if (p.BreakPageBefore) props.Append(new W.PageBreakBefore());
        if (list is not null)
            props.Append(new W.NumberingProperties(new W.NumberingLevelReference { Val = Math.Min(level, 8) },
                new W.NumberingId { Val = list.NumId }));

        var spacing = new W.SpacingBetweenLines
        {
            Before = Units.DipToTwips(p.Margin.Top).ToString(CultureInfo.InvariantCulture),
            After = Units.DipToTwips(p.Margin.Bottom).ToString(CultureInfo.InvariantCulture),
            Line = ((int)Math.Round(ctx.Model.Styles.LineSpacingOf(p) * 240)).ToString(CultureInfo.InvariantCulture),
            LineRule = W.LineSpacingRuleValues.Auto,
        };
        props.Append(spacing);

        var indent = new W.Indentation();
        var hasIndent = false;
        if (list is null && p.Margin.Left > 0.5)
        {
            indent.Left = Units.DipToTwips(p.Margin.Left).ToString(CultureInfo.InvariantCulture);
            hasIndent = true;
        }
        if (p.Margin.Right > 0.5)
        {
            indent.Right = Units.DipToTwips(p.Margin.Right).ToString(CultureInfo.InvariantCulture);
            hasIndent = true;
        }
        if (Math.Abs(p.TextIndent) > 0.5)
        {
            if (p.TextIndent > 0) indent.FirstLine = Units.DipToTwips(p.TextIndent).ToString(CultureInfo.InvariantCulture);
            else indent.Hanging = Units.DipToTwips(-p.TextIndent).ToString(CultureInfo.InvariantCulture);
            hasIndent = true;
        }
        if (hasIndent) props.Append(indent);

        var justification = p.TextAlignment switch
        {
            TextAlignment.Center => W.JustificationValues.Center,
            TextAlignment.Right => W.JustificationValues.Right,
            TextAlignment.Justify => W.JustificationValues.Both,
            _ => (W.JustificationValues?)null,
        };
        if (justification is not null) props.Append(new W.Justification { Val = justification.Value });

        var para = new W.Paragraph(props);
        foreach (var inline in p.Inlines) WriteInline(inline, para, ctx, style);
        ctx.EmitBoundaries(p.ContentEnd, para);
        return para;
    }

    private static W.Table WriteTable(Table table, Context ctx)
    {
        var grids = table.RowGroups.Select(g => (Group: g, Grid: new TableGrid(g))).ToList();
        var columnCount = Math.Max(1, Math.Max(table.Columns.Count, grids.Select(g => g.Grid.ColumnCount).DefaultIfEmpty(1).Max()));
        var totalWidth = ctx.Model.PageSetup.ContentWidth;
        var widths = Enumerable.Range(0, columnCount).Select(i =>
        {
            if (i < table.Columns.Count && table.Columns[i].Width.IsAbsolute) return table.Columns[i].Width.Value;
            return totalWidth / columnCount;
        }).ToArray();

        var tbl = new W.Table();
        tbl.Append(new W.TableProperties(
            new W.TableWidth { Type = W.TableWidthUnitValues.Dxa, Width = Units.DipToTwips(widths.Sum()).ToString(CultureInfo.InvariantCulture) },
            new W.TableBorders(
                new W.TopBorder { Val = W.BorderValues.Single, Size = 4, Color = "A6A6A6" },
                new W.LeftBorder { Val = W.BorderValues.Single, Size = 4, Color = "A6A6A6" },
                new W.BottomBorder { Val = W.BorderValues.Single, Size = 4, Color = "A6A6A6" },
                new W.RightBorder { Val = W.BorderValues.Single, Size = 4, Color = "A6A6A6" },
                new W.InsideHorizontalBorder { Val = W.BorderValues.Single, Size = 4, Color = "A6A6A6" },
                new W.InsideVerticalBorder { Val = W.BorderValues.Single, Size = 4, Color = "A6A6A6" }),
            new W.TableLayout { Type = W.TableLayoutValues.Fixed }));

        var grid = new W.TableGrid();
        foreach (var w in widths) grid.Append(new W.GridColumn { Width = Units.DipToTwips(w).ToString(CultureInfo.InvariantCulture) });
        tbl.Append(grid);

        foreach (var (group, cells) in grids)
        for (var rowIndex = 0; rowIndex < group.Rows.Count; rowIndex++)
        {
            var tr = new W.TableRow();
            foreach (var slot in cells.Slots.Where(s => s.Row <= rowIndex && s.Row + s.Rows > rowIndex).OrderBy(s => s.Column))
            {
                var cell = slot.Cell;
                var span = slot.Columns;
                var width = widths.Skip(slot.Column).Take(span).Sum();
                var tcPr = new W.TableCellProperties(new W.TableCellWidth
                {
                    Type = W.TableWidthUnitValues.Dxa,
                    Width = Units.DipToTwips(width).ToString(CultureInfo.InvariantCulture),
                });
                if (span > 1) tcPr.Append(new W.GridSpan { Val = span });
                if (slot.Rows > 1) tcPr.Append(new W.VerticalMerge { Val = slot.Row == rowIndex ? W.MergedCellValues.Restart : W.MergedCellValues.Continue });
                if (cell.Background is SolidColorBrush bg && bg.Color.A > 0 && bg.Color != Colors.White)
                    tcPr.Append(new W.Shading { Val = W.ShadingPatternValues.Clear, Fill = Hex(bg.Color), Color = "auto" });

                var tc = new W.TableCell(tcPr);
                if (slot.Row == rowIndex)
                    foreach (var block in cell.Blocks) WriteBlock(block, tc, ctx, null, 0);
                if (!tc.Elements<W.Paragraph>().Any()) tc.Append(new W.Paragraph());
                // Una tabla anidada no puede ser el último elemento de la celda.
                if (tc.LastChild is W.Table) tc.Append(new W.Paragraph());
                tr.Append(tc);
            }
            if (tr.Elements<W.TableCell>().Any()) tbl.Append(tr);
        }
        return tbl;
    }

    /// <summary>Bibliografía dentro de su control de contenido y con el campo de Word, para que Word pueda actualizarla.</summary>
    private static W.SdtBlock WriteBibliography(Section section, Context ctx)
    {
        var content = new W.SdtContentBlock();
        foreach (var block in section.Blocks) WriteBlock(block, content, ctx, null, 0);
        var paragraphs = content.Elements<W.Paragraph>().ToList();
        var first = paragraphs.Skip(1).FirstOrDefault() ?? paragraphs.FirstOrDefault();
        if (first is null) content.Append(first = new W.Paragraph());
        var last = content.Elements<W.Paragraph>().Last();
        var start = new[]
        {
            new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin }),
            new W.Run(new W.FieldCode(" BIBLIOGRAPHY ") { Space = SpaceProcessingModeValues.Preserve }),
            new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Separate }),
        };
        var at = first.ParagraphProperties is null ? 0 : 1;
        for (var i = 0; i < start.Length; i++) first.InsertAt(start[i], at + i);
        last.Append(new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.End }));
        return new W.SdtBlock(new W.SdtProperties(new W.SdtId { Val = 2 },
            new W.SdtContentDocPartObject(new W.DocPartGallery { Val = "Bibliographies" }, new W.DocPartUnique())), content);
    }

    private static W.SdtBlock WriteToc(Section toc, Context ctx)
    {
        var content = new W.SdtContentBlock();
        var tabPosition = Units.DipToTwips(ctx.Model.PageSetup.ContentWidth);
        foreach (var block in toc.Blocks)
        {
            if (block is Paragraph title)
            {
                var para = new W.Paragraph(new W.ParagraphProperties(new W.ParagraphStyleId { Val = "TOCHeading" }));
                para.Append(TextRun(WriterDocumentModel.PlainText(title), null));
                content.Append(para);
            }
            else if (block is Table table)
            {
                foreach (var row in table.RowGroups.SelectMany(g => g.Rows))
                {
                    if (row.Tag is not TocEntry entry) continue;
                    var para = new W.Paragraph(new W.ParagraphProperties(
                        new W.ParagraphStyleId { Val = "TOC" + Math.Clamp(entry.Level, 1, 3) },
                        new W.Tabs(new W.TabStop { Val = W.TabStopValues.Right, Leader = W.TabStopLeaderCharValues.Dot, Position = tabPosition })));
                    para.Append(TextRun(entry.Text, null));
                    para.Append(new W.Run(new W.TabChar()));
                    para.Append(TextRun(entry.Page?.ToString(CultureInfo.InvariantCulture) ?? "", null));
                    content.Append(para);
                }
            }
        }
        if (!content.HasChildren) content.Append(new W.Paragraph());

        return new W.SdtBlock(
            new W.SdtProperties(
                new W.SdtId { Val = 1 },
                new W.SdtContentDocPartObject(new W.DocPartGallery { Val = "Table of Contents" }, new W.DocPartUnique())),
            content);
    }

    // ─────────────────────────────── Texto ───────────────────────────────

    private static void WriteInline(Inline inline, OpenXmlElement parent, Context ctx, ParagraphStyleDef style)
    {
        switch (inline)
        {
            case Run { Tag: FootnoteReference fn } mark:
                var note = ctx.Model.Footnotes.FirstOrDefault(f => f.Id == fn.Id);
                if (note is null) break;
                parent.Append(new W.Run(
                    new W.RunProperties(new W.VerticalTextAlignment { Val = W.VerticalPositionValues.Superscript }),
                    note.IsEndnote ? new W.EndnoteReference { Id = ctx.NoteId(note) } : new W.FootnoteReference { Id = ctx.NoteId(note) }));
                if (mark.Text.Length > note.Label.Length && mark.Text.StartsWith(note.Label, StringComparison.Ordinal))
                    parent.Append(TextRun(mark.Text[note.Label.Length..], null)); // escrito pegado a la marca
                foreach (var (_, action) in ctx.BoundariesIn(mark)) action?.Invoke(parent);
                break;
            case Run { Tag: MergeField or CitationReference } fieldRun:
                var display = (fieldRun.Tag as MergeField)?.Display;
                var extra = display is not null && fieldRun.Text.Length > display.Length && fieldRun.Text.StartsWith(display, StringComparison.Ordinal) ? fieldRun.Text[display.Length..] : "";
                var result = RunProperties(fieldRun, style);
                if (display is not null) result.RemoveAllChildren<W.Shading>(); // el fondo sólo es una ayuda en pantalla
                parent.Append(new W.SimpleField(TextRun(extra.Length > 0 ? display! : fieldRun.Text, result))
                    { Instruction = (fieldRun.Tag as MergeField)?.Instruction ?? ((CitationReference)fieldRun.Tag).Instruction });
                if (extra.Length > 0) parent.Append(TextRun(extra, null));
                foreach (var (_, action) in ctx.BoundariesIn(fieldRun)) action?.Invoke(parent);
                break;
            case Run run:
                WriteRun(run, parent, ctx, style);
                break;
            case Hyperlink link when link.NavigateUri is not null && link.NavigateUri.IsAbsoluteUri:
                var rel = ctx.Main.AddHyperlinkRelationship(link.NavigateUri, isExternal: true);
                var hyperlink = new W.Hyperlink { Id = rel.Id, History = OnOffValue.FromBoolean(true) };
                foreach (var child in link.Inlines) WriteInline(child, hyperlink, ctx, style);
                parent.Append(hyperlink);
                break;
            case Span span:
                foreach (var child in span.Inlines) WriteInline(child, parent, ctx, style);
                break;
            case LineBreak:
                parent.Append(new W.Run(new W.Break()));
                break;
            case InlineUIContainer { Child: Image image } when image.Tag is ImageData:
                parent.Append(ImageRun(image, ctx));
                break;
            case InlineUIContainer { Child: FrameworkElement shape } when shape.Tag is ShapeData data:
                parent.Append(ShapeRun(data, ctx));
                break;
        }
    }

    private static void WriteRun(Run run, OpenXmlElement parent, Context ctx, ParagraphStyleDef style)
    {
        var text = run.Text;
        var change = run.Tag as TrackedChange;
        var boundaries = ctx.BoundariesIn(run);
        var cursor = 0;
        foreach (var (offset, action) in boundaries.Append((text.Length, (Action<OpenXmlElement>?)null)))
        {
            if (offset > cursor)
            {
                var piece = text[cursor..offset];
                var r = TextRun(piece, RunProperties(run, style), change?.Kind == TrackedChangeKind.Delete);
                if (change is null) parent.Append(r);
                else
                {
                    OpenXmlElement wrapper = change.Kind == TrackedChangeKind.Insert
                        ? new W.InsertedRun { Id = ctx.NextRevisionId(), Author = change.Author, Date = change.Date }
                        : new W.DeletedRun { Id = ctx.NextRevisionId(), Author = change.Author, Date = change.Date };
                    wrapper.Append(r);
                    parent.Append(wrapper);
                }
                cursor = offset;
            }
            action?.Invoke(parent);
        }
    }

    private static W.Run TextRun(string text, W.RunProperties? props, bool deleted = false)
    {
        var run = new W.Run();
        if (props is not null && props.HasChildren) run.Append(props);
        var parts = text.Split('\t');
        for (var i = 0; i < parts.Length; i++)
        {
            if (i > 0) run.Append(new W.TabChar());
            if (parts[i].Length == 0) continue;
            var clean = ControlChars().Replace(parts[i], "");
            run.Append(deleted
                ? new W.DeletedText(clean) { Space = SpaceProcessingModeValues.Preserve }
                : new W.Text(clean) { Space = SpaceProcessingModeValues.Preserve });
        }
        return run;
    }

    [GeneratedRegex(@"[\u0000-\u0008\u000B\u000C\u000E-\u001F￼]")]
    private static partial Regex ControlChars();

    /// <summary>Sólo se escribe lo que difiere del estilo del párrafo, como hace Word.</summary>
    private static W.RunProperties RunProperties(Run run, ParagraphStyleDef style)
    {
        var rp = new W.RunProperties();
        var family = run.FontFamily.Source;
        if (!string.Equals(family, style.FontFamily, StringComparison.OrdinalIgnoreCase))
            rp.Append(new W.RunFonts { Ascii = family, HighAnsi = family, ComplexScript = family });
        var bold = run.FontWeight.ToOpenTypeWeight() >= 600;
        if (bold != style.Bold) rp.Append(new W.Bold { Val = OnOffValue.FromBoolean(bold) });
        var italic = run.FontStyle == FontStyles.Italic;
        if (italic != style.Italic) rp.Append(new W.Italic { Val = OnOffValue.FromBoolean(italic) });

        var decorations = run.TextDecorations;
        var inheritedDecorations = Ancestors(run).OfType<Inline>().Where(i => i.TextDecorations is { Count: > 0 })
            .SelectMany(i => i.TextDecorations).ToList();
        var allDecorations = (decorations ?? new TextDecorationCollection()).Concat(inheritedDecorations).ToList();
        var change = run.Tag as TrackedChange;
        if (change is null && allDecorations.Any(d => d.Location == TextDecorationLocation.Strikethrough)) rp.Append(new W.Strike());

        if (run.Foreground is SolidColorBrush fg)
        {
            var color = Hex(fg.Color);
            if (change is null && !string.Equals("#" + color, style.Color, StringComparison.OrdinalIgnoreCase))
                rp.Append(new W.Color { Val = color });
        }

        var sizePt = Units.DipToPt(run.FontSize);
        if (Math.Abs(sizePt - style.FontSizePt) > 0.1)
        {
            var half = ((int)Math.Round(sizePt * 2)).ToString(CultureInfo.InvariantCulture);
            rp.Append(new W.FontSize { Val = half });
            rp.Append(new W.FontSizeComplexScript { Val = half });
        }

        var background = run.Background ?? Ancestors(run).OfType<TextElement>().Select(e => e.Background).FirstOrDefault(b => b is not null);
        if (change is null && background is SolidColorBrush bg && bg.Color.A > 0)
        {
            var highlight = HighlightFor(bg.Color);
            if (highlight is not null) rp.Append(new W.Highlight { Val = highlight.Value });
            else rp.Append(new W.Shading { Val = W.ShadingPatternValues.Clear, Fill = Hex(bg.Color), Color = "auto" });
        }

        if (change is null && allDecorations.Any(d => d.Location == TextDecorationLocation.Underline))
            rp.Append(new W.Underline { Val = W.UnderlineValues.Single });

        var baseline = run.BaselineAlignment;
        if (baseline == BaselineAlignment.Superscript)
            rp.Append(new W.VerticalTextAlignment { Val = W.VerticalPositionValues.Superscript });
        else if (baseline == BaselineAlignment.Subscript)
            rp.Append(new W.VerticalTextAlignment { Val = W.VerticalPositionValues.Subscript });

        return SortRunProperties(rp);
    }

    /// <summary>El esquema de Word exige un orden concreto dentro de w:rPr.</summary>
    private static W.RunProperties SortRunProperties(W.RunProperties rp)
    {
        var order = new[]
        {
            typeof(W.RunStyle), typeof(W.RunFonts), typeof(W.Bold), typeof(W.Italic), typeof(W.Strike), typeof(W.Color),
            typeof(W.FontSize), typeof(W.FontSizeComplexScript), typeof(W.Highlight), typeof(W.Underline),
            typeof(W.Shading), typeof(W.VerticalTextAlignment),
        };
        var children = rp.ChildElements.Select(c => c.CloneNode(true)).ToList();
        var sorted = new W.RunProperties();
        foreach (var child in children.OrderBy(c => Array.IndexOf(order, c.GetType()))) sorted.Append(child);
        return sorted;
    }

    private static IEnumerable<DependencyObject> Ancestors(DependencyObject element)
    {
        for (var e = LogicalTreeHelper.GetParent(element); e is not null and not Paragraph; e = LogicalTreeHelper.GetParent(e))
            yield return e;
    }

    private static readonly (Color Color, W.HighlightColorValues Value)[] HighlightPalette =
    {
        (Colors.Yellow, W.HighlightColorValues.Yellow), (Color.FromRgb(0, 255, 0), W.HighlightColorValues.Green),
        (Colors.Cyan, W.HighlightColorValues.Cyan), (Colors.Magenta, W.HighlightColorValues.Magenta),
        (Colors.Blue, W.HighlightColorValues.Blue), (Colors.Red, W.HighlightColorValues.Red),
        (Color.FromRgb(211, 211, 211), W.HighlightColorValues.LightGray),
    };

    private static W.HighlightColorValues? HighlightFor(Color c)
    {
        foreach (var (color, value) in HighlightPalette)
            if (color.R == c.R && color.G == c.G && color.B == c.B) return value;
        return null;
    }

    public static string Hex(Color c) => $"{c.R:X2}{c.G:X2}{c.B:X2}";

    // ─────────────────────────────── Imágenes ───────────────────────────────

    private static W.Run ImageRun(Image image, Context ctx)
    {
        var data = (ImageData)image.Tag;
        var width = double.IsNaN(image.Width) ? image.ActualWidth : image.Width;
        var height = double.IsNaN(image.Height) ? image.ActualHeight : image.Height;
        if (width <= 0 || height <= 0)
        {
            var source = image.Source as System.Windows.Media.Imaging.BitmapSource;
            width = source?.Width ?? 200;
            height = source?.Height ?? 150;
        }
        return Drawing(data.Bytes, data.ContentType, width, height, "Imagen", ctx);
    }

    private static W.Run ShapeRun(ShapeData data, Context ctx) =>
        Drawing(ShapeFactory.RenderPng(data), "image/png", data.Width, data.Height, data.Encode(), ctx);

    private static W.Run Drawing(byte[] bytes, string contentType, double widthDip, double heightDip, string description, Context ctx)
    {
        var partType = contentType switch
        {
            "image/jpeg" => ImagePartType.Jpeg,
            "image/gif" => ImagePartType.Gif,
            "image/bmp" => ImagePartType.Bmp,
            "image/x-emf" or "image/emf" => ImagePartType.Emf,
            "image/x-wmf" or "image/wmf" => ImagePartType.Wmf,
            "image/tiff" => ImagePartType.Tiff,
            "image/svg+xml" => ImagePartType.Svg,
            _ => ImagePartType.Png,
        };
        var part = ctx.Main.AddImagePart(partType);
        using (var stream = new MemoryStream(bytes)) part.FeedData(stream);
        var relId = ctx.Main.GetIdOfPart(part);
        var id = ctx.NextDrawingId();
        var cx = Units.DipToEmu(widthDip);
        var cy = Units.DipToEmu(heightDip);

        var inline = new DW.Inline(
            new DW.Extent { Cx = cx, Cy = cy },
            new DW.EffectExtent { LeftEdge = 0L, TopEdge = 0L, RightEdge = 0L, BottomEdge = 0L },
            new DW.DocProperties { Id = id, Name = $"Imagen {id}", Description = description },
            new DW.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoChangeAspect = true }),
            new A.Graphic(new A.GraphicData(
                new PIC.Picture(
                    new PIC.NonVisualPictureProperties(
                        new PIC.NonVisualDrawingProperties { Id = 0U, Name = $"imagen{id}" },
                        new PIC.NonVisualPictureDrawingProperties()),
                    new PIC.BlipFill(new A.Blip { Embed = relId }, new A.Stretch(new A.FillRectangle())),
                    new PIC.ShapeProperties(
                        new A.Transform2D(new A.Offset { X = 0L, Y = 0L }, new A.Extents { Cx = cx, Cy = cy }),
                        new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle })))
            { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }))
        {
            DistanceFromTop = 0U, DistanceFromBottom = 0U, DistanceFromLeft = 0U, DistanceFromRight = 0U,
        };
        return new W.Run(new W.Drawing(inline));
    }

    // ─────────────────────────────── Partes ───────────────────────────────

    private static void WriteStyles(MainDocumentPart main, StyleSet styles)
    {
        var part = main.AddNewPart<StyleDefinitionsPart>();
        var normal = styles.Normal;
        var root = new W.Styles(new W.DocDefaults(
            new W.RunPropertiesDefault(new W.RunPropertiesBaseStyle(
                new W.RunFonts { Ascii = normal.FontFamily, HighAnsi = normal.FontFamily, ComplexScript = normal.FontFamily, EastAsia = normal.FontFamily },
                new W.FontSize { Val = ((int)(normal.FontSizePt * 2)).ToString(CultureInfo.InvariantCulture) },
                new W.FontSizeComplexScript { Val = ((int)(normal.FontSizePt * 2)).ToString(CultureInfo.InvariantCulture) },
                new W.Languages { Val = "es-DO" })),
            new W.ParagraphPropertiesDefault(new W.ParagraphPropertiesBaseStyle(
                new W.SpacingBetweenLines { After = "160", Line = "259", LineRule = W.LineSpacingRuleValues.Auto }))));

        foreach (var s in styles.Styles) root.Append(StyleElement(s));

        root.Append(new W.Style(new W.StyleName { Val = "TOC Heading" }, new W.BasedOn { Val = StyleSet.Heading1Id },
            new W.NextParagraphStyle { Val = StyleSet.NormalId }, new W.UIPriority { Val = 39 })
        { Type = W.StyleValues.Paragraph, StyleId = "TOCHeading" });
        for (var level = 1; level <= 3; level++)
        {
            root.Append(new W.Style(new W.StyleName { Val = "toc " + level }, new W.BasedOn { Val = StyleSet.NormalId },
                new W.NextParagraphStyle { Val = StyleSet.NormalId }, new W.UIPriority { Val = 39 },
                new W.StyleParagraphProperties(new W.SpacingBetweenLines { After = "100" },
                    new W.Indentation { Left = ((level - 1) * 220).ToString(CultureInfo.InvariantCulture) }))
            { Type = W.StyleValues.Paragraph, StyleId = "TOC" + level });
        }
        part.Styles = root;
    }

    private static W.Style StyleElement(ParagraphStyleDef s)
    {
        var style = new W.Style { Type = W.StyleValues.Paragraph, StyleId = s.Id, Default = s.Id == StyleSet.NormalId ? true : null };
        style.Append(new W.StyleName { Val = s.WordName });
        if (s.Id != StyleSet.NormalId)
        {
            style.Append(new W.BasedOn { Val = StyleSet.NormalId });
            style.Append(new W.NextParagraphStyle { Val = StyleSet.NormalId });
        }
        style.Append(new W.UIPriority { Val = s.OutlineLevel > 0 ? 9 : 1 });
        style.Append(new W.PrimaryStyle());

        var ppr = new W.StyleParagraphProperties();
        if (s.OutlineLevel > 0) ppr.Append(new W.KeepNext());
        ppr.Append(new W.SpacingBetweenLines
        {
            Before = Units.DipToTwips(Units.PtToDip(s.SpaceBeforePt)).ToString(CultureInfo.InvariantCulture),
            After = Units.DipToTwips(Units.PtToDip(s.SpaceAfterPt)).ToString(CultureInfo.InvariantCulture),
            Line = ((int)Math.Round(s.LineSpacing * 240)).ToString(CultureInfo.InvariantCulture),
            LineRule = W.LineSpacingRuleValues.Auto,
        });
        if (s.IndentLeftPt > 0)
            ppr.Append(new W.Indentation { Left = Units.DipToTwips(Units.PtToDip(s.IndentLeftPt)).ToString(CultureInfo.InvariantCulture) });
        if (s.Alignment == TextAlignment.Center) ppr.Append(new W.Justification { Val = W.JustificationValues.Center });
        if (s.OutlineLevel > 0) ppr.Append(new W.OutlineLevel { Val = s.OutlineLevel - 1 });
        style.Append(ppr);

        var rpr = new W.StyleRunProperties(
            new W.RunFonts { Ascii = s.FontFamily, HighAnsi = s.FontFamily, ComplexScript = s.FontFamily });
        if (s.Bold) rpr.Append(new W.Bold());
        if (s.Italic) rpr.Append(new W.Italic());
        rpr.Append(new W.Color { Val = s.Color.TrimStart('#') });
        var half = ((int)Math.Round(s.FontSizePt * 2)).ToString(CultureInfo.InvariantCulture);
        rpr.Append(new W.FontSize { Val = half });
        rpr.Append(new W.FontSizeComplexScript { Val = half });
        style.Append(rpr);
        return style;
    }

    private static void WriteComments(MainDocumentPart main, Context ctx)
    {
        if (ctx.Model.Comments.Count == 0) return;
        var part = main.AddNewPart<WordprocessingCommentsPart>();
        var comments = new W.Comments();
        foreach (var c in ctx.Model.Comments)
        {
            var comment = new W.Comment { Id = c.Id.ToString(CultureInfo.InvariantCulture), Author = c.Author, Date = c.Date, Initials = c.Initials };
            foreach (var line in c.Text.Split('\n'))
                comment.Append(new W.Paragraph(TextRun(line.TrimEnd('\r'), null)));
            comments.Append(comment);
        }
        part.Comments = comments;
    }

    private static void WriteFootnotes(MainDocumentPart main, WriterDocumentModel model, Context ctx)
    {
        if (model.Footnotes.Count == 0) return;
        W.Paragraph Body(Footnote f, OpenXmlElement mark) => new(
            new W.Run(new W.RunProperties(new W.VerticalTextAlignment { Val = W.VerticalPositionValues.Superscript }), mark),
            TextRun(" " + f.Text, new W.RunProperties(new W.FontSize { Val = "20" })));
        var settings = new W.Settings();
        if (model.Footnotes.Any(f => !f.IsEndnote))
        {
            var footnotes = new W.Footnotes(
                new W.Footnote(new W.Paragraph(new W.Run(new W.SeparatorMark()))) { Type = W.FootnoteEndnoteValues.Separator, Id = -1 },
                new W.Footnote(new W.Paragraph(new W.Run(new W.ContinuationSeparatorMark()))) { Type = W.FootnoteEndnoteValues.ContinuationSeparator, Id = 0 });
            foreach (var f in model.Footnotes.Where(f => !f.IsEndnote)) footnotes.Append(new W.Footnote(Body(f, new W.FootnoteReferenceMark())) { Id = ctx.NoteId(f) });
            main.AddNewPart<FootnotesPart>().Footnotes = footnotes;
            settings.Append(new W.FootnoteDocumentWideProperties(new W.FootnoteSpecialReference { Id = -1 }, new W.FootnoteSpecialReference { Id = 0 }));
        }
        if (model.Footnotes.Any(f => f.IsEndnote))
        {
            var endnotes = new W.Endnotes(
                new W.Endnote(new W.Paragraph(new W.Run(new W.SeparatorMark()))) { Type = W.FootnoteEndnoteValues.Separator, Id = -1 },
                new W.Endnote(new W.Paragraph(new W.Run(new W.ContinuationSeparatorMark()))) { Type = W.FootnoteEndnoteValues.ContinuationSeparator, Id = 0 });
            foreach (var f in model.Footnotes.Where(f => f.IsEndnote)) endnotes.Append(new W.Endnote(Body(f, new W.EndnoteReferenceMark())) { Id = ctx.NoteId(f) });
            main.AddNewPart<EndnotesPart>().Endnotes = endnotes;
            settings.Append(new W.EndnoteDocumentWideProperties(new W.EndnoteSpecialReference { Id = -1 }, new W.EndnoteSpecialReference { Id = 0 }));
        }
        main.AddNewPart<DocumentSettingsPart>().Settings = settings;
    }

    private static W.SectionProperties SectionProperties(MainDocumentPart main, WriterDocumentModel model)
    {
        var sect = new W.SectionProperties();
        var hf = model.HeaderFooter;
        if (hf.HasHeader)
        {
            var header = main.AddNewPart<HeaderPart>();
            header.Header = new W.Header(HeaderFooterParagraphs(hf.HeaderText, hf.PageNumbers == PageNumberPosition.HeaderRight
                ? W.JustificationValues.Right : null).ToArray<OpenXmlElement>());
            sect.Append(new W.HeaderReference { Type = W.HeaderFooterValues.Default, Id = main.GetIdOfPart(header) });
        }
        if (hf.HasFooter)
        {
            var footer = main.AddNewPart<FooterPart>();
            var numberAlign = hf.PageNumbers switch
            {
                PageNumberPosition.FooterCenter => W.JustificationValues.Center,
                PageNumberPosition.FooterRight => W.JustificationValues.Right,
                _ => (W.JustificationValues?)null,
            };
            footer.Footer = new W.Footer(HeaderFooterParagraphs(hf.FooterText, numberAlign).ToArray<OpenXmlElement>());
            sect.Append(new W.FooterReference { Type = W.HeaderFooterValues.Default, Id = main.GetIdOfPart(footer) });
        }

        var ps = model.PageSetup;
        sect.Append(new W.PageSize
        {
            Width = (UInt32Value)(uint)Units.DipToTwips(ps.Width),
            Height = (UInt32Value)(uint)Units.DipToTwips(ps.Height),
            Orient = ps.Orientation == PageOrientation.Landscape ? W.PageOrientationValues.Landscape : W.PageOrientationValues.Portrait,
        });
        sect.Append(new W.PageMargin
        {
            Top = Units.DipToTwips(ps.MarginTop),
            Bottom = Units.DipToTwips(ps.MarginBottom),
            Left = (UInt32Value)(uint)Units.DipToTwips(ps.MarginLeft),
            Right = (UInt32Value)(uint)Units.DipToTwips(ps.MarginRight),
            Header = 708U, Footer = 708U, Gutter = 0U,
        });
        sect.Append(new W.Columns
        {
            ColumnCount = (Int16Value)(short)Math.Max(1, ps.Columns),
            Space = Units.DipToTwips(ps.ColumnGap).ToString(CultureInfo.InvariantCulture),
        });
        return sect;
    }

    private static IEnumerable<W.Paragraph> HeaderFooterParagraphs(string text, W.JustificationValues? pageNumberAlignment)
    {
        if (text.Length > 0)
        {
            foreach (var line in text.Replace("\r", "").Split('\n'))
                yield return FieldParagraph(line, null);
        }
        if (pageNumberAlignment is not null)
            yield return FieldParagraph(HeaderFooter.PageField, pageNumberAlignment);
    }

    private static W.Paragraph FieldParagraph(string text, W.JustificationValues? alignment)
    {
        var para = new W.Paragraph();
        if (alignment is not null) para.Append(new W.ParagraphProperties(new W.Justification { Val = alignment.Value }));
        foreach (var piece in FieldSplit().Split(text))
        {
            if (piece.Length == 0) continue;
            if (piece == HeaderFooter.PageField || piece == HeaderFooter.NumPagesField)
            {
                var instruction = piece == HeaderFooter.PageField ? " PAGE " : " NUMPAGES ";
                para.Append(new W.SimpleField(new W.Run(new W.Text("1"))) { Instruction = instruction });
            }
            else para.Append(TextRun(piece, null));
        }
        return para;
    }

    [GeneratedRegex(@"(\{PAGE\}|\{NUMPAGES\})")]
    private static partial Regex FieldSplit();

    // ─────────────────────────────── Contexto ───────────────────────────────

    private sealed class ListInfo
    {
        public int NumId { get; init; }
    }

    private sealed class Context
    {
        private readonly List<W.AbstractNum> _abstractNums = new();
        private readonly List<W.NumberingInstance> _instances = new();
        private readonly HashSet<int> _startedComments = new();
        private readonly HashSet<int> _endedComments = new();
        private uint _drawingId;
        private int _revisionId;

        public Context(MainDocumentPart main, WriterDocumentModel model)
        {
            Main = main;
            Model = model;
        }

        public MainDocumentPart Main { get; }
        public WriterDocumentModel Model { get; }

        public uint NextDrawingId() => ++_drawingId;

        /// <summary>Número de la nota en el archivo: 1, 2, 3… por separado para las notas al pie y al final.</summary>
        public int NoteId(Footnote note) => Model.Footnotes.Where(f => f.IsEndnote == note.IsEndnote).TakeWhile(f => f != note).Count() + 1;
        public string NextRevisionId() => (++_revisionId).ToString(CultureInfo.InvariantCulture);

        public ListInfo CreateList(List list)
        {
            var abstractId = _abstractNums.Count + 1;
            var formats = new TextMarkerStyle[9];
            CollectMarkers(list, 0, formats);
            var abstractNum = new W.AbstractNum(new W.MultiLevelType { Val = W.MultiLevelValues.HybridMultilevel }) { AbstractNumberId = abstractId };
            for (var level = 0; level < 9; level++)
            {
                var marker = formats[level];
                if (marker == default) marker = DefaultMarker(formats[0], level);
                var (fmt, text) = Format(marker, level);
                var indent = 720 + level * 360;
                abstractNum.Append(new W.Level(
                    new W.StartNumberingValue { Val = level == 0 ? Math.Max(1, list.StartIndex) : 1 },
                    new W.NumberingFormat { Val = fmt },
                    new W.LevelText { Val = text },
                    new W.LevelJustification { Val = W.LevelJustificationValues.Left },
                    new W.PreviousParagraphProperties(new W.Indentation
                    {
                        Left = indent.ToString(CultureInfo.InvariantCulture),
                        Hanging = "360",
                    }))
                { LevelIndex = level });
            }
            _abstractNums.Add(abstractNum);
            var numId = _instances.Count + 1;
            _instances.Add(new W.NumberingInstance(new W.AbstractNumId { Val = abstractId }) { NumberID = numId });
            return new ListInfo { NumId = numId };
        }

        private static void CollectMarkers(List list, int level, TextMarkerStyle[] formats)
        {
            if (level >= 9) return;
            if (formats[level] == default) formats[level] = list.MarkerStyle == default ? TextMarkerStyle.Disc : list.MarkerStyle;
            foreach (var item in list.ListItems)
            foreach (var nested in item.Blocks.OfType<List>())
                CollectMarkers(nested, level + 1, formats);
        }

        private static TextMarkerStyle DefaultMarker(TextMarkerStyle top, int level)
        {
            var bullets = new[] { TextMarkerStyle.Disc, TextMarkerStyle.Circle, TextMarkerStyle.Square };
            var numbers = new[] { TextMarkerStyle.Decimal, TextMarkerStyle.LowerLatin, TextMarkerStyle.LowerRoman };
            var isBullet = top is TextMarkerStyle.Disc or TextMarkerStyle.Circle or TextMarkerStyle.Square or TextMarkerStyle.Box or TextMarkerStyle.None;
            return (isBullet ? bullets : numbers)[level % 3];
        }

        private static (W.NumberFormatValues Format, string Text) Format(TextMarkerStyle marker, int level) => marker switch
        {
            TextMarkerStyle.Decimal => (W.NumberFormatValues.Decimal, $"%{level + 1}."),
            TextMarkerStyle.LowerLatin => (W.NumberFormatValues.LowerLetter, $"%{level + 1})"),
            TextMarkerStyle.UpperLatin => (W.NumberFormatValues.UpperLetter, $"%{level + 1}."),
            TextMarkerStyle.LowerRoman => (W.NumberFormatValues.LowerRoman, $"%{level + 1}."),
            TextMarkerStyle.UpperRoman => (W.NumberFormatValues.UpperRoman, $"%{level + 1}."),
            TextMarkerStyle.Circle => (W.NumberFormatValues.Bullet, "o"),
            TextMarkerStyle.Square or TextMarkerStyle.Box => (W.NumberFormatValues.Bullet, "▪"),
            _ => (W.NumberFormatValues.Bullet, "•"),
        };

        public void WriteNumbering()
        {
            if (_instances.Count == 0) return;
            var part = Main.AddNewPart<NumberingDefinitionsPart>();
            var numbering = new W.Numbering();
            foreach (var a in _abstractNums) numbering.Append(a);
            foreach (var n in _instances) numbering.Append(n);
            part.Numbering = numbering;
        }

        /// <summary>Marcas de inicio/fin de comentarios que caen dentro de un Run.</summary>
        public List<(int Offset, Action<OpenXmlElement>? Action)> BoundariesIn(Run run)
        {
            var list = new List<(int, Action<OpenXmlElement>?)>();
            foreach (var c in Model.Comments)
            {
                if (!_startedComments.Contains(c.Id) && Contains(run, c.Start, out var startOffset))
                {
                    var id = c.Id;
                    list.Add((startOffset, parent => StartComment(parent, id)));
                }
                if (!_endedComments.Contains(c.Id) && Contains(run, c.End, out var endOffset))
                {
                    var id = c.Id;
                    list.Add((endOffset, parent => EndComment(parent, id)));
                }
            }
            return list.OrderBy(b => b.Item1).ToList();
        }

        public void EmitBoundaries(TextPointer paragraphEnd, OpenXmlElement paragraph)
        {
            foreach (var c in Model.Comments)
            {
                if (SamePosition(c.Start, paragraphEnd) && !_startedComments.Contains(c.Id)) StartComment(paragraph, c.Id);
                if (SamePosition(c.End, paragraphEnd) && _startedComments.Contains(c.Id) && !_endedComments.Contains(c.Id))
                    EndComment(paragraph, c.Id);
            }
        }

        private void StartComment(OpenXmlElement parent, int id)
        {
            if (!_startedComments.Add(id)) return;
            parent.Append(new W.CommentRangeStart { Id = id.ToString(CultureInfo.InvariantCulture) });
        }

        private void EndComment(OpenXmlElement parent, int id)
        {
            if (!_startedComments.Contains(id) || !_endedComments.Add(id)) return;
            var target = parent is W.Hyperlink ? parent.Parent ?? parent : parent;
            parent.Append(new W.CommentRangeEnd { Id = id.ToString(CultureInfo.InvariantCulture) });
            target.Append(new W.Run(new W.CommentReference { Id = id.ToString(CultureInfo.InvariantCulture) }));
        }

        public void CloseOpenComments(W.Body body)
        {
            var last = body.Elements<W.Paragraph>().LastOrDefault();
            if (last is null) body.Append(last = new W.Paragraph());
            foreach (var c in Model.Comments)
            {
                if (!_startedComments.Contains(c.Id)) StartComment(last, c.Id);
                if (!_endedComments.Contains(c.Id)) EndComment(last, c.Id);
            }
        }

        private static bool Contains(Run run, TextPointer pointer, out int offset)
        {
            offset = 0;
            try
            {
                if (run.ContentStart.CompareTo(pointer) > 0 || pointer.CompareTo(run.ContentEnd) > 0) return false;
                offset = Math.Clamp(run.ContentStart.GetOffsetToPosition(pointer), 0, run.Text.Length);
                return true;
            }
            catch (ArgumentException)
            {
                return false; // el puntero pertenece a otro documento
            }
        }

        private static bool SamePosition(TextPointer a, TextPointer b)
        {
            try { return a.CompareTo(b) == 0; }
            catch (ArgumentException) { return false; }
        }
    }
}
