using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using NovaOffice.Pdf.Engine.Editing;
using NovaOffice.Pdf.Engine.Pdfium;
using NovaOffice.Pdf.Engine.Writing;

namespace NovaOffice.Pdf.Tests;

public class EditingTests
{
    internal static byte[] Sample(int pages = 2)
    {
        byte[] bytes = Array.Empty<byte>();
        Sta.Run(() =>
        {
            var builder = new PdfDocumentBuilder(new PdfBuildOptions { Title = "Muestra" });
            for (var i = 0; i < pages; i++) builder.AddPage(WriterTests.SamplePage(), new Size(816, 1056));
            bytes = builder.ToBytes();
        });
        return bytes;
    }

    private static byte[] Edit(byte[] bytes, Action<PdfiumDocument> action)
    {
        using var doc = PdfiumDocument.Load(bytes);
        action(doc);
        return doc.Save();
    }

    internal static byte[] Png(int w, int h, Color color, bool alpha = false)
    {
        byte[] result = Array.Empty<byte>();
        Sta.Run(() =>
        {
            var pixels = new byte[w * h * 4];
            for (var i = 0; i < pixels.Length; i += 4)
            {
                var noise = (byte)((i * 7919) % 97);
                pixels[i] = (byte)(color.B ^ noise); pixels[i + 1] = (byte)(color.G ^ noise); pixels[i + 2] = (byte)(color.R ^ noise);
                pixels[i + 3] = alpha && i % 8 == 0 ? (byte)0 : (byte)255;
            }
            var encoder = new PngBitmapEncoder();
            encoder.Frames.Add(BitmapFrame.Create(BitmapSource.Create(w, h, 96, 96, PixelFormats.Bgra32, null, pixels, w * 4)));
            using var ms = new MemoryStream();
            encoder.Save(ms);
            result = ms.ToArray();
        });
        return result;
    }

    [Fact]
    public void Organizar_paginas_girar_mover_eliminar_extraer_combinar_dividir()
    {
        var blank = PdfDocumentOps.CreateBlank(612, 792, 3);
        var bytes = Edit(blank, d =>
        {
            d.InsertBlankPage(3, 792, 612);    // apaisada al final
            d.SetRotation(0, 1);
            d.MovePages(new[] { 3 }, 0);       // la apaisada pasa a ser la primera
            d.DeletePage(2);
        });
        using (var doc = PdfiumDocument.Load(bytes))
        {
            Assert.Equal(3, doc.PageCount);
            Assert.Equal(792, doc.GetPageSize(0).Width, 1);
            Assert.Equal(1, doc.GetRotation(1));
            Assert.Equal(792, doc.GetPageSize(1).Width, 1); // girada 90°: se ve apaisada
        }
        var sample = Sample(2);
        var merged = PdfDocumentOps.Merge(new[] { sample, bytes });
        using (var doc = PdfiumDocument.Load(merged)) Assert.Equal(5, doc.PageCount);
        var extracted = PdfDocumentOps.Extract(merged, new[] { 1, 0 });
        using (var doc = PdfiumDocument.Load(extracted))
        {
            Assert.Equal(2, doc.PageCount);
            Assert.Contains("señor García", doc.GetPageText(0));
        }
        Assert.Equal(3, PdfDocumentOps.SplitEvery(merged, 2).Count);
        Assert.Equal(new[] { 0, 1, 2, 4 }, PdfDocumentOps.ParseRanges("1-3, 5, 9", 5));
        Assert.Equal(new[] { 2, 1, 0 }, PdfDocumentOps.ParseRanges("3-1", 5));
    }

    [Fact]
    public void Editar_texto_conserva_la_fuente_si_tiene_los_caracteres()
    {
        var bytes = Sample(1);
        using var doc = PdfiumDocument.Load(bytes);
        var title = PdfiumEditing.ListObjects(doc, 0).First(o => o.Kind == PdfObjectKind.Text && o.Text.Contains("Informe"));
        Assert.True(title.FontEmbedded);
        Assert.Contains("Calibri", title.FontName);
        Assert.InRange(title.FontSize, 23, 25); // 32 DIP = 24 pt

        // Mismos caracteres ya presentes en la línea: se conserva Calibri incrustada.
        var kept = PdfiumEditing.EditText(doc, 0, title.Index, "Informe anual García");
        Assert.False(kept.FontReplaced);
        var after = PdfiumEditing.ListObjects(doc, 0).First(o => o.Kind == PdfObjectKind.Text && o.Text.Contains("Informe"));
        Assert.Equal("Informe anual García", after.Text);
        Assert.Contains("Calibri", after.FontName);

        // Caracteres que el subconjunto no tiene (X, Z, 9): fuente estándar parecida.
        var replaced = PdfiumEditing.EditText(doc, 0, after.Index, "XYZ 2099");
        Assert.True(replaced.FontReplaced);
        Assert.StartsWith("Helvetica", replaced.FontUsed);
        var saved = doc.Save();
        using var reopened = PdfiumDocument.Load(saved);
        Assert.Contains("XYZ 2099", reopened.GetPageText(0));
        Assert.DoesNotContain("Informe anual", reopened.GetPageText(0));
    }

    [Fact]
    public void Editar_texto_conserva_los_degradados_de_la_pagina()
    {
        var bytes = Sample(1);
        Assert.Empty(PdfDocumentOps.PagesWithPatterns(bytes, new[] { 0 })); // los degradados propios van en Form XObjects
        using var doc = PdfiumDocument.Load(bytes);
        var title = PdfiumEditing.ListObjects(doc, 0).First(o => o.Kind == PdfObjectKind.Text && o.Text.Contains("Informe"));
        PdfiumEditing.EditText(doc, 0, title.Index, "Informe");
        using var edited = PdfiumDocument.Load(doc.Save());
        Sta.Run(() =>
        {
            // Centro del rectángulo con degradado naranja→carmesí (72+100, 220+50 DIP).
            var image = new FormatConvertedBitmap(edited.Render(0, 1), PixelFormats.Bgra32, null, 0);
            var pixel = new byte[4];
            image.CopyPixels(new Int32Rect((int)(172 * 0.75), (int)(270 * 0.75), 1, 1), pixel, 4, 0);
            Assert.True(pixel[2] > 180, $"El degradado se perdió: R={pixel[2]} G={pixel[1]} B={pixel[0]}");
        });
    }

    [Fact]
    public void Agregar_texto_e_imagen_mover_y_eliminar_objetos()
    {
        var bytes = Edit(Sample(1), d =>
        {
            PdfiumEditing.AddText(d, 0, new Point(100, 700), "Texto añadido\nSegunda línea", "Times-Bold", 14, Colors.DarkRed);
            PdfiumEditing.AddImage(d, 0, new Rect(300, 600, 120, 80), Png(60, 40, Colors.SteelBlue));
        });
        using var doc = PdfiumDocument.Load(bytes);
        Assert.Contains("Texto añadido", doc.GetPageText(0));
        Assert.Contains("Segunda línea", doc.GetPageText(0));
        var objects = PdfiumEditing.ListObjects(doc, 0);
        var image = objects.Last(o => o.Kind == PdfObjectKind.Image);
        Assert.Equal(300, image.Bounds.X, 0);
        Assert.Equal(600, image.Bounds.Y, 0);
        Assert.Equal(120, image.Bounds.Width, 0);
        PdfiumEditing.MoveObject(doc, 0, image.Index, new Vector(10, 20));
        var moved = PdfiumEditing.ListObjects(doc, 0).First(o => o.Index == image.Index);
        Assert.Equal(310, moved.Bounds.X, 0);
        Assert.Equal(620, moved.Bounds.Y, 0);
        PdfiumEditing.ResizeImage(doc, 0, image.Index, new Rect(50, 50, 200, 100));
        Assert.Equal(200, PdfiumEditing.ListObjects(doc, 0).First(o => o.Index == image.Index).Bounds.Width, 0);
        var text = PdfiumEditing.ListObjects(doc, 0).First(o => o.Text.Contains("Segunda"));
        PdfiumEditing.DeleteObject(doc, 0, text.Index);
        Assert.DoesNotContain("Segunda", doc.GetPageText(0));
    }

    [Fact]
    public void Anotaciones_se_guardan_con_apariencia_y_se_pueden_borrar()
    {
        var bytes = Sample(1);
        using (var doc = PdfiumDocument.Load(bytes))
        {
            var hit = doc.Search("señor García", false, false)[0];
            PdfAnnotator.AddTextMarkup(doc, 0, MarkupKind.Highlight, hit.Rects, Colors.Yellow, "Ana", "Revisar nombre");
            PdfAnnotator.AddTextMarkup(doc, 0, MarkupKind.StrikeOut, hit.Rects, Colors.Red, "Ana");
            PdfAnnotator.AddNote(doc, 0, new Point(500, 50), "Comentario de prueba", "Luis", Colors.Gold);
            PdfAnnotator.AddInk(doc, 0, new[] { (IReadOnlyList<Point>)new[] { new Point(100, 500), new Point(150, 520), new Point(200, 500) } }, Colors.Blue, 2, "Ana");
            PdfAnnotator.AddShape(doc, 0, ShapeKind.Rectangle, new Point(100, 550), new Point(250, 620), Colors.Green, null, 2, "Ana");
            PdfAnnotator.AddShape(doc, 0, ShapeKind.Arrow, new Point(300, 550), new Point(400, 620), Colors.Red, null, 2, "Ana");
            PdfAnnotator.AddStamp(doc, 0, new Point(450, 700), "APROBADO", Colors.Green, "Ana");
            PdfAnnotator.AddTextBox(doc, 0, new Rect(80, 650, 200, 20), "Un cuadro de texto que se ajusta en varias líneas automáticamente", 10, Colors.Black, true, "Ana");
            PdfAnnotator.AddImageStamp(doc, 0, new Rect(300, 720, 120, 50), Png(120, 50, Colors.Black, alpha: true), "Ana", "Firma");
            bytes = doc.Save();
        }
        var raw = Encoding.Latin1.GetString(bytes);
        Assert.Equal(9, System.Text.RegularExpressions.Regex.Matches(raw, "/Subtype\\s*/(Highlight|StrikeOut|Text|Ink|Square|Stamp)").Count);
        Assert.True(System.Text.RegularExpressions.Regex.Matches(raw, "/AP\\s*<<").Count >= 9, "Cada anotación debe llevar su apariencia");

        using var reopened = PdfiumDocument.Load(bytes);
        var annots = PdfiumEditing.ListAnnotations(reopened, 0);
        Assert.Equal(9, annots.Count);
        var highlight = annots.First(a => a.Subtype == "Highlight");
        Assert.Equal("Ana", highlight.Author);
        Assert.Equal("Revisar nombre", highlight.Contents);
        Assert.Single(highlight.Quads);
        Assert.Contains(annots, a => a.Subtype == "Text" && a.Contents == "Comentario de prueba");
        var stamp = annots.First(a => a.Subtype == "Stamp" && a.Contents == "APROBADO");
        PdfiumEditing.MoveAnnotation(reopened, 0, stamp.Index, new Rect(50, 50, stamp.Bounds.Width, stamp.Bounds.Height));
        Assert.Equal(50, PdfiumEditing.ListAnnotations(reopened, 0)[stamp.Index].Bounds.X, 0);
        PdfiumEditing.RemoveAnnotation(reopened, 0, highlight.Index);
        Assert.Equal(8, PdfiumEditing.ListAnnotations(reopened, 0).Count);
    }

    [Fact]
    public void Marca_de_agua_encabezado_pie_y_numeracion()
    {
        var bytes = Edit(Sample(3), d =>
        {
            PdfStamper.AddWatermark(d, new WatermarkOptions("CONFIDENCIAL", Opacity: 0.3), new[] { 0, 1, 2 });
            PdfStamper.AddHeaderFooter(d, new HeaderFooterOptions(HeaderLeft: "{archivo}", FooterCenter: "Página {n} de {total}"), new[] { 0, 1, 2 }, "informe.pdf");
        });
        using var doc = PdfiumDocument.Load(bytes);
        Assert.Contains("CONFIDENCIAL", doc.GetPageText(1));
        Assert.Contains("Página 2 de 3", doc.GetPageText(1));
        Assert.Contains("informe.pdf", doc.GetPageText(2));
        Assert.Matches(@"/ca\s*0?\.29", Encoding.Latin1.GetString(bytes)); // opacidad del 30 %
    }

    [Fact]
    public void Ocultar_datos_elimina_el_texto_de_forma_permanente()
    {
        var bytes = Sample(1);
        using (var doc = PdfiumDocument.Load(bytes))
        {
            var hit = doc.Search("1.250.000", false, false)[0];
            PdfAnnotator.AddNote(doc, 0, new Point(hit.Rects[0].X, hit.Rects[0].Y), "nota sobre la cifra", "Ana", Colors.Gold);
            var area = hit.Rects[0];
            area.Inflate(2, 2);
            PdfiumEditing.Redact(doc, 0, new[] { area });
            bytes = doc.Save();
        }
        using var reopened = PdfiumDocument.Load(bytes);
        var text = reopened.GetPageText(0);
        Assert.DoesNotContain("1.250.000", text);
        Assert.Contains("noviembre", text);       // lo demás sigue siendo buscable
        Assert.Contains("García", text);
        Assert.Empty(PdfiumEditing.ListAnnotations(reopened, 0));
        Assert.All(PdfiumEditing.ListObjects(reopened, 0), o => Assert.True(o.Kind is PdfObjectKind.Image or PdfObjectKind.Text));
        Assert.DoesNotContain("1.250", Encoding.Latin1.GetString(bytes));
    }

    [Fact]
    public void Comprimir_reduce_imagenes_grandes()
    {
        byte[] big = Array.Empty<byte>();
        Sta.Run(() =>
        {
            var builder = new PdfDocumentBuilder(new PdfBuildOptions { Quality = PdfQuality.High });
            var visual = new DrawingVisual();
            var image = PdfiumEditing.Decode(Png(1600, 1200, Colors.Orange));
            using (var dc = visual.RenderOpen()) dc.DrawImage(image, new Rect(48, 48, 300, 225));
            builder.AddPage(visual, new Size(816, 1056));
            big = builder.ToBytes();
        });
        using var doc = PdfiumDocument.Load(big);
        Assert.Equal(1, PdfiumEditing.CompressImages(doc, 100, 60));
        var small = PdfDocumentOps.Optimize(doc.Save());
        Assert.True(small.Length < big.Length / 2, $"{small.Length} >= {big.Length / 2}");
    }

    [Fact]
    public void Formularios_crear_rellenar_y_leer()
    {
        var bytes = PdfDocumentOps.CreateBlank();
        using (var mapper = PdfiumDocument.Load(bytes))
        {
            bytes = PdfForms.AddField(bytes, mapper, 0, new Rect(72, 72, 200, 22), PdfFieldKind.Text, "Nombre");
        }
        using (var mapper = PdfiumDocument.Load(bytes))
        {
            bytes = PdfForms.AddField(bytes, mapper, 0, new Rect(72, 110, 16, 16), PdfFieldKind.CheckBox, "Acepta");
        }
        using (var mapper = PdfiumDocument.Load(bytes))
        {
            bytes = PdfForms.AddField(bytes, mapper, 0, new Rect(72, 140, 150, 22), PdfFieldKind.ComboBox, "País", new[] { "República Dominicana", "España", "México" });
        }
        using (var mapper = PdfiumDocument.Load(bytes))
        {
            bytes = PdfForms.AddField(bytes, mapper, 0, new Rect(72, 180, 150, 60), PdfFieldKind.ListBox, "Intereses", new[] { "Lectura", "Música", "Deporte" });
        }
        using (var mapper = PdfiumDocument.Load(bytes))
        {
            bytes = PdfForms.AddField(bytes, mapper, 0, new Rect(72, 260, 100, 24), PdfFieldKind.PushButton, "Limpiar", label: "Limpiar", action: PdfButtonAction.ResetForm);
            var fields = PdfForms.Read(bytes, mapper);
            Assert.Equal(new[] { PdfFieldKind.Text, PdfFieldKind.CheckBox, PdfFieldKind.ComboBox, PdfFieldKind.ListBox }, fields.Take(4).Select(f => f.Kind));
        }
        List<PdfFormField> read;
        using (var mapper = PdfiumDocument.Load(bytes))
        {
            read = PdfForms.Read(bytes, mapper).ToList();
            Assert.Equal(5, read.Count);
            Assert.Equal("País", read[2].Name);
            Assert.Equal(3, read[2].Options.Count);
            Assert.Equal(72, read[0].Bounds.X, 0);
            Assert.Equal(72, read[0].Bounds.Y, 0);
            Assert.False(read[1].Checked);
        }
        var values = new Dictionary<(int, int), string>
        {
            [(0, read[0].AnnotIndex)] = "María Pérez",
            [(0, read[1].AnnotIndex)] = "true",
            [(0, read[2].AnnotIndex)] = "España",
            [(0, read[3].AnnotIndex)] = "Música",
        };
        bytes = PdfForms.SetValues(bytes, values);
        using (var mapper = PdfiumDocument.Load(bytes))
        {
            var filled = PdfForms.Read(bytes, mapper);
            Assert.Equal("María Pérez", filled[0].Value);
            Assert.True(filled[1].Checked);
            Assert.Equal("España", filled[2].Value);
            Assert.Equal("Música", filled[3].Value);
        }
        bytes = PdfForms.RemoveField(bytes, 0, read[4].AnnotIndex);
        using (var mapper = PdfiumDocument.Load(bytes)) Assert.Equal(4, PdfForms.Read(bytes, mapper).Count);
    }

    [Fact]
    public void Contrasena_protege_y_se_puede_quitar()
    {
        var bytes = Sample(1);
        var protectedBytes = PdfSecurity.Protect(bytes, new PdfProtection("abrir123", "dueño456", AllowPrint: true, AllowCopy: false, AllowEdit: false, AllowAnnotations: false, AllowForms: true));
        Assert.True(PdfiumDocument.NeedsPassword(protectedBytes));
        Assert.Throws<PdfPasswordException>(() => PdfiumDocument.Load(protectedBytes, "mala"));
        using (var doc = PdfiumDocument.Load(protectedBytes, "abrir123"))
        {
            Assert.True(doc.IsEncrypted);
            Assert.Contains("García", doc.GetPageText(0));
        }
        var open = PdfSecurity.RemoveProtection(protectedBytes, "dueño456");
        Assert.False(PdfiumDocument.NeedsPassword(open));
        using var plain = PdfiumDocument.Load(open);
        Assert.False(plain.IsEncrypted);
    }

    [Fact]
    public async Task Firma_digital_valida_y_detecta_modificaciones()
    {
        using var rsa = RSA.Create(2048);
        var request = new CertificateRequest("CN=Ana Pérez, O=NovaOffice Pruebas", rsa, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
        using var cert = request.CreateSelfSigned(DateTimeOffset.Now.AddDays(-1), DateTimeOffset.Now.AddYears(1));
        var bytes = Sample(1);
        var signed = await PdfSecurity.SignAsync(bytes, new PdfSignatureRequest(cert, 0, new Rect(380, 900, 200, 60), "Aprobación", "Santo Domingo", "", Visible: true));
        var info = Assert.Single(PdfSecurity.Verify(signed));
        Assert.True(info.IntegrityValid, info.Error);
        Assert.True(info.CoversWholeDocument);
        Assert.Equal("Ana Pérez", info.Signer);
        Assert.NotNull(info.SignedAt);
        Assert.False(info.CertificateTrusted); // autofirmado: no es de una autoridad de confianza

        // Cambiar un byte del contenido firmado invalida la firma.
        var tampered = (byte[])signed.Clone();
        var index = Encoding.Latin1.GetString(tampered).IndexOf("Muestra", StringComparison.Ordinal);
        tampered[index] = (byte)'X';
        Assert.False(Assert.Single(PdfSecurity.Verify(tampered)).IntegrityValid);

        using var doc = PdfiumDocument.Load(signed);
        Assert.Contains("García", doc.GetPageText(0));
    }

    [Fact]
    public void Marcadores_agregar_renombrar_eliminar()
    {
        var bytes = PdfDocumentOps.AddBookmark(Sample(2), "Capítulo 1", 0);
        bytes = PdfDocumentOps.AddBookmark(bytes, "Sección 1.1", 1, new[] { 0 });
        bytes = PdfDocumentOps.AddBookmark(bytes, "Anexo", 1);
        bytes = PdfDocumentOps.RenameBookmark(bytes, new[] { 1 }, "Anexos");
        using (var doc = PdfiumDocument.Load(bytes))
        {
            var marks = doc.GetBookmarks();
            Assert.Equal(new[] { "Capítulo 1", "Anexos" }, marks.Select(m => m.Title));
            Assert.Equal("Sección 1.1", marks[0].Children[0].Title);
            Assert.Equal(1, marks[0].Children[0].PageIndex);
        }
        bytes = PdfDocumentOps.DeleteBookmark(bytes, new[] { 0, 0 });
        using var after = PdfiumDocument.Load(bytes);
        Assert.Empty(after.GetBookmarks()[0].Children);
    }

    [Fact]
    public void Convertir_a_pdfa_mantiene_texto_buscable_y_marcadores()
    {
        var bytes = PdfDocumentOps.AddBookmark(Sample(2), "Inicio", 0);
        byte[] pdfa = Array.Empty<byte>();
        Sta.Run(() =>
        {
            using var doc = PdfiumDocument.Load(bytes);
            pdfa = PdfDocumentOps.ToPdfA(doc, PdfQuality.Standard, "Archivo", "Ana");
        });
        var raw = Encoding.Latin1.GetString(pdfa);
        Assert.Contains("/GTS_PDFA1", raw);
        using var converted = PdfiumDocument.Load(pdfa);
        Assert.Equal(2, converted.PageCount);
        Assert.Contains("García", converted.GetPageText(1));
        Assert.Equal("Inicio", converted.GetBookmarks()[0].Title);
        Assert.Single(converted.Search("noviembre", false, false).Where(h => h.PageIndex == 0));
    }

    [Fact]
    public void Crear_pdf_desde_imagenes()
    {
        byte[] bytes = Array.Empty<byte>();
        Sta.Run(() => bytes = PdfDocumentOps.FromImages(new[] { Png(400, 300, Colors.Teal), Png(300, 400, Colors.Purple) }, ImagePageSize.Letter));
        using var doc = PdfiumDocument.Load(bytes);
        Assert.Equal(2, doc.PageCount);
        Assert.Equal(792, doc.GetPageSize(0).Width, 1);   // imagen horizontal → página apaisada
        Assert.Equal(612, doc.GetPageSize(1).Width, 1);
        Sta.Run(() => Assert.True(WriterTests.CountNonWhite(doc.Render(0, 0.5)) > 1000));
    }
}
