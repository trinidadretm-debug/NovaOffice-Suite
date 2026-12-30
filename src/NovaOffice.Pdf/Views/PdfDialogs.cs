using System.Printing;
using System.Security.Cryptography.X509Certificates;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Ink;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Microsoft.Win32;
using NovaOffice.Pdf.Engine.Editing;
using NovaOffice.Pdf.Engine.Pdfium;
using NovaOffice.UI.Dialogs;

namespace NovaOffice.Pdf.Views;

/// <summary>Crear una firma: dibujada con el ratón o lápiz, escrita con letra manuscrita, o desde una imagen.</summary>
public static class SignatureDialog
{
    public static byte[]? Show(Window? owner, string name)
    {
        var window = new Window
        {
            Title = "Crear firma",
            Owner = owner,
            Width = 560,
            SizeToContent = SizeToContent.Height,
            ResizeMode = ResizeMode.NoResize,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            ShowInTaskbar = false,
            FontFamily = new FontFamily("Segoe UI"),
            FontSize = 13,
        };
        window.SetResourceReference(Control.BackgroundProperty, "Brush.Window");
        window.SetResourceReference(Control.ForegroundProperty, "Brush.Text");

        var tabs = new TabControl { Margin = new Thickness(16, 16, 16, 8), Height = 260 };

        var ink = new InkCanvas { Background = Brushes.White, Height = 180 };
        ink.DefaultDrawingAttributes = new DrawingAttributes { Color = Color.FromRgb(0x10, 0x20, 0x60), Width = 3, Height = 3, FitToCurve = true };
        var clear = new Button { Content = "Borrar", HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 6, 0, 0), Padding = new Thickness(10, 3, 10, 3) };
        clear.Click += (_, _) => ink.Strokes.Clear();
        var drawPanel = new StackPanel { Margin = new Thickness(8) };
        drawPanel.Children.Add(new Border { BorderBrush = Brushes.Gray, BorderThickness = new Thickness(1), Child = ink });
        drawPanel.Children.Add(clear);
        tabs.Items.Add(new TabItem { Header = "Dibujar", Content = drawPanel });

        var typed = new TextBox { Text = name, FontSize = 16, Padding = new Thickness(4) };
        var fonts = new ComboBox { ItemsSource = new[] { "Segoe Script", "Ink Free", "Lucida Handwriting", "Segoe Print", "Gabriola" }, SelectedIndex = 0, Margin = new Thickness(0, 8, 0, 8) };
        var preview = new TextBlock { FontSize = 40, Foreground = new SolidColorBrush(Color.FromRgb(0x10, 0x20, 0x60)), Height = 90, TextTrimming = TextTrimming.CharacterEllipsis };
        void UpdatePreview()
        {
            preview.Text = typed.Text;
            preview.FontFamily = new FontFamily((string)fonts.SelectedItem);
        }
        typed.TextChanged += (_, _) => UpdatePreview();
        fonts.SelectionChanged += (_, _) => UpdatePreview();
        UpdatePreview();
        var typePanel = new StackPanel { Margin = new Thickness(8) };
        typePanel.Children.Add(typed);
        typePanel.Children.Add(fonts);
        typePanel.Children.Add(new Border { Background = Brushes.White, Child = preview, Padding = new Thickness(8, 0, 8, 0) });
        tabs.Items.Add(new TabItem { Header = "Escribir", Content = typePanel });

        byte[]? fileImage = null;
        var imagePreview = new Image { Height = 160, Stretch = Stretch.Uniform };
        var pick = new Button { Content = "Elegir imagen…", HorizontalAlignment = HorizontalAlignment.Left, Padding = new Thickness(10, 3, 10, 3), Margin = new Thickness(0, 0, 0, 8) };
        pick.Click += (_, _) =>
        {
            var dialog = new OpenFileDialog { Filter = "Imágenes|*.png;*.jpg;*.jpeg;*.bmp;*.gif", Title = "Imagen de la firma" };
            if (dialog.ShowDialog(window) != true) return;
            fileImage = File.ReadAllBytes(dialog.FileName);
            imagePreview.Source = BitmapFrame.Create(new MemoryStream(fileImage), BitmapCreateOptions.None, BitmapCacheOption.OnLoad);
        };
        var imagePanel = new StackPanel { Margin = new Thickness(8) };
        imagePanel.Children.Add(pick);
        imagePanel.Children.Add(new Border { Background = Brushes.White, Child = imagePreview });
        imagePanel.Children.Add(new TextBlock { Text = "Recomendado: PNG con fondo transparente.", Opacity = 0.7, FontSize = 12, Margin = new Thickness(0, 6, 0, 0) });
        tabs.Items.Add(new TabItem { Header = "Imagen", Content = imagePanel });

        byte[]? result = null;
        var ok = new Button { Content = "Usar firma", IsDefault = true, MinWidth = 100, Padding = new Thickness(12, 5, 12, 5), Margin = new Thickness(0, 0, 8, 0) };
        var cancel = new Button { Content = "Cancelar", IsCancel = true, MinWidth = 90, Padding = new Thickness(12, 5, 12, 5) };
        ok.Click += (_, _) =>
        {
            result = tabs.SelectedIndex switch
            {
                0 => ink.Strokes.Count == 0 ? null : RenderInk(ink),
                1 => typed.Text.Trim().Length == 0 ? null : RenderTyped(typed.Text.Trim(), (string)fonts.SelectedItem),
                _ => fileImage,
            };
            if (result is null)
            {
                DialogBuilder.Error(window, "Primero cree la firma.", "Firma");
                return;
            }
            window.DialogResult = true;
        };
        var buttons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(16, 4, 16, 16) };
        buttons.Children.Add(ok);
        buttons.Children.Add(cancel);
        var root = new StackPanel();
        root.Children.Add(tabs);
        root.Children.Add(buttons);
        window.Content = root;
        return window.ShowDialog() == true ? result : null;
    }

    private static byte[] RenderInk(InkCanvas ink)
    {
        var bounds = ink.Strokes.GetBounds();
        bounds.Inflate(6, 6);
        const double scale = 3;
        var visual = new DrawingVisual();
        using (var dc = visual.RenderOpen())
        {
            dc.PushTransform(new MatrixTransform(scale, 0, 0, scale, -bounds.X * scale, -bounds.Y * scale));
            ink.Strokes.Draw(dc);
        }
        return Png(visual, (int)Math.Ceiling(bounds.Width * scale), (int)Math.Ceiling(bounds.Height * scale));
    }

    private static byte[] RenderTyped(string text, string font)
    {
        var formatted = new FormattedText(text, System.Globalization.CultureInfo.CurrentCulture, FlowDirection.LeftToRight,
            new Typeface(font), 120, new SolidColorBrush(Color.FromRgb(0x10, 0x20, 0x60)), 1);
        var visual = new DrawingVisual();
        using (var dc = visual.RenderOpen()) dc.DrawText(formatted, new Point(10, 4));
        return Png(visual, (int)Math.Ceiling(formatted.WidthIncludingTrailingWhitespace + 20), (int)Math.Ceiling(formatted.Height + 8));
    }

    private static byte[] Png(Visual visual, int w, int h)
    {
        var rtb = new RenderTargetBitmap(Math.Max(1, w), Math.Max(1, h), 96, 96, PixelFormats.Pbgra32);
        rtb.Render(visual);
        var encoder = new PngBitmapEncoder();
        encoder.Frames.Add(BitmapFrame.Create(rtb));
        using var ms = new MemoryStream();
        encoder.Save(ms);
        return ms.ToArray();
    }
}

/// <summary>Firma digital: certificado de Windows o archivo .pfx/.p12, motivo, lugar y apariencia visible.</summary>
public static class DigitalSignatureDialog
{
    public static PdfSignatureRequest? Show(Window? owner, int pageCount, int currentPage, string timestampServer = "")
    {
        var certificates = PdfSecurity.SigningCertificates();
        var b = new DialogBuilder(owner, "Firma digital", 520, 150);
        b.Note("La firma digital garantiza quién firmó y que el documento no se modificó después. Necesita un certificado personal (de una autoridad certificadora o de su organización).");
        var items = certificates.Select((c, i) => ((object)i, $"{c.GetNameInfo(X509NameType.SimpleName, false)} — emitido por {c.GetNameInfo(X509NameType.SimpleName, true)} (hasta {c.NotAfter:d})")).ToList();
        items.Add(("pfx", "Desde un archivo .pfx / .p12…"));
        var cert = b.Row("Certificado:", DialogBuilder.Combo(items, items[0].Item1));
        var reason = b.Row("Motivo:", DialogBuilder.Box("Apruebo este documento"));
        var location = b.Row("Lugar:", DialogBuilder.Box(""));
        var page = b.Row("Página de la firma:", DialogBuilder.Combo(Enumerable.Range(0, pageCount).Select(i => (i, (i + 1).ToString())), currentPage));
        var visible = b.Row("Firma visible:", new CheckBox { IsChecked = true });
        b.Note("La firma visible se coloca en la esquina inferior derecha de la página elegida.");
        var timestamp = b.Row("Sello de tiempo:", DialogBuilder.Box(timestampServer));
        b.Note("Opcional: dirección de una autoridad de sellado (RFC 3161), por ejemplo http://timestamp.digicert.com. Certifica la fecha de la firma. Sólo se le envía un resumen cifrado, no el documento.");
        X509Certificate2? chosen = null;
        bool Validate()
        {
            if (timestamp.Text.Trim().Length > 0 && !(Uri.TryCreate(timestamp.Text.Trim(), UriKind.Absolute, out var uri) && uri.Scheme is "http" or "https"))
            {
                DialogBuilder.Error(b.Window, "La dirección del sello de tiempo debe empezar por http:// o https://.", "Firma digital");
                return false;
            }
            if (cert.SelectedValue is int index)
            {
                chosen = certificates[index];
                return true;
            }
            var dialog = new OpenFileDialog { Filter = "Certificados|*.pfx;*.p12", Title = "Certificado de firma" };
            if (dialog.ShowDialog(b.Window) != true) return false;
            var password = PasswordPrompt.Ask(b.Window, Path.GetFileName(dialog.FileName), "Contraseña del certificado:");
            if (password is null) return false;
            try
            {
                chosen = X509CertificateLoader.LoadPkcs12FromFile(dialog.FileName, password, X509KeyStorageFlags.UserKeySet);
                if (!chosen.HasPrivateKey) throw new System.Security.Cryptography.CryptographicException("El archivo no contiene la clave privada.");
                return true;
            }
            catch (System.Security.Cryptography.CryptographicException ex)
            {
                DialogBuilder.Error(b.Window, "No se pudo abrir el certificado.\n\n" + ex.Message, "Firma digital");
                return false;
            }
        }
        if (!b.Show(Validate, "Firmar") || chosen is null) return null;
        return new PdfSignatureRequest(chosen, (int)page.SelectedValue, Rect.Empty, reason.Text, location.Text, "", visible.IsChecked == true) { TimestampServer = timestamp.Text.Trim() };
    }
}

public static class StampDialogs
{
    private static IReadOnlyList<int> Pages(string text, int count) =>
        text.Trim().Length == 0 ? Enumerable.Range(0, count).ToList() : PdfDocumentOps.ParseRanges(text, count);

    public static (WatermarkOptions Options, IReadOnlyList<int> Pages)? Watermark(Window? owner, int pageCount)
    {
        var b = new DialogBuilder(owner, "Marca de agua", 480);
        var text = b.Row("Texto:", DialogBuilder.Box("CONFIDENCIAL"));
        byte[]? image = null;
        var pick = new Button { Content = "O usar una imagen…", HorizontalAlignment = HorizontalAlignment.Left, Padding = new Thickness(8, 2, 8, 2) };
        pick.Click += (_, _) =>
        {
            var dialog = new OpenFileDialog { Filter = "Imágenes|*.png;*.jpg;*.jpeg;*.bmp" };
            if (dialog.ShowDialog(b.Window) != true) return;
            image = File.ReadAllBytes(dialog.FileName);
            pick.Content = Path.GetFileName(dialog.FileName);
        };
        b.Row("Imagen:", pick);
        var size = b.Row("Tamaño de letra:", DialogBuilder.Combo(new[] { (48.0, "48"), (60.0, "60"), (72.0, "72"), (96.0, "96"), (120.0, "120") }, 72.0));
        var color = b.Row("Color:", DialogBuilder.Combo(new[] { (Colors.Gray, "Gris"), (Color.FromRgb(0xB4, 0x12, 0x3A), "Carmesí"), (Color.FromRgb(0x1A, 0x5F, 0xB4), "Azul"), (Colors.Black, "Negro") }, Colors.Gray));
        var opacity = b.Row("Opacidad:", DialogBuilder.Combo(new[] { (0.15, "15 %"), (0.25, "25 %"), (0.4, "40 %"), (0.6, "60 %") }, 0.25));
        var angle = b.Row("Orientación:", DialogBuilder.Combo(new[] { (45.0, "Diagonal"), (0.0, "Horizontal") }, 45.0));
        var behind = b.Row("Detrás del contenido:", new CheckBox());
        var pages = b.Row("Páginas (vacío = todas):", DialogBuilder.Box(""));
        if (!b.Show(() => text.Text.Trim().Length > 0 || image is not null, "Aplicar")) return null;
        var options = new WatermarkOptions(text.Text.Trim(), (double)size.SelectedValue, "Helvetica-Bold", (Color)color.SelectedValue,
            (double)opacity.SelectedValue, (double)angle.SelectedValue, behind.IsChecked == true, image);
        return (options, Pages(pages.Text, pageCount));
    }

    public static (HeaderFooterOptions Options, IReadOnlyList<int> Pages)? HeaderFooter(Window? owner, int pageCount, bool numbersOnly)
    {
        var b = new DialogBuilder(owner, numbersOnly ? "Numerar páginas" : "Encabezado y pie de página", 520);
        TextBox? hl = null, hc = null, hr = null, fl = null, fc = null, fr = null;
        ComboBox? position = null, format = null;
        if (numbersOnly)
        {
            position = b.Row("Posición:", DialogBuilder.Combo(new[] { ("fc", "Pie, centrado"), ("fr", "Pie, derecha"), ("fl", "Pie, izquierda"), ("hr", "Encabezado, derecha"), ("hc", "Encabezado, centrado") }, "fc"));
            format = b.Row("Formato:", DialogBuilder.Combo(new[] { ("Página {n} de {total}", "Página 1 de 10"), ("{n}", "1"), ("- {n} -", "- 1 -"), ("{n}/{total}", "1/10") }, "Página {n} de {total}"));
        }
        else
        {
            b.Note("Puede usar {n} (número de página), {total}, {fecha} y {archivo}.");
            hl = b.Row("Encabezado izquierda:", DialogBuilder.Box(""));
            hc = b.Row("Encabezado centro:", DialogBuilder.Box(""));
            hr = b.Row("Encabezado derecha:", DialogBuilder.Box("{fecha}"));
            fl = b.Row("Pie izquierda:", DialogBuilder.Box("{archivo}"));
            fc = b.Row("Pie centro:", DialogBuilder.Box(""));
            fr = b.Row("Pie derecha:", DialogBuilder.Box("Página {n} de {total}"));
        }
        var size = b.Row("Tamaño de letra:", DialogBuilder.Combo(new[] { (8.0, "8"), (9.0, "9"), (10.0, "10"), (11.0, "11"), (12.0, "12") }, 10.0));
        var start = b.Row("Empezar en el número:", DialogBuilder.Box("1"));
        var pages = b.Row("Páginas (vacío = todas):", DialogBuilder.Box(""));
        if (!b.Show(okText: "Aplicar")) return null;
        var first = int.TryParse(start.Text, out var n) ? n : 1;
        HeaderFooterOptions options;
        if (numbersOnly)
        {
            var f = (string)format!.SelectedValue;
            var pos = (string)position!.SelectedValue;
            options = new HeaderFooterOptions(
                HeaderCenter: pos == "hc" ? f : "", HeaderRight: pos == "hr" ? f : "",
                FooterLeft: pos == "fl" ? f : "", FooterCenter: pos == "fc" ? f : "", FooterRight: pos == "fr" ? f : "",
                FontSize: (double)size.SelectedValue, StartNumber: first);
        }
        else
        {
            options = new HeaderFooterOptions(hl!.Text, hc!.Text, hr!.Text, fl!.Text, fc!.Text, fr!.Text, (double)size.SelectedValue, StartNumber: first);
        }
        return (options, Pages(pages.Text, pageCount));
    }
}

public static class FieldDialog
{
    public static (string Name, IReadOnlyList<string> Options, string Label, PdfButtonAction Action, bool Multiline)? Show(Window? owner, PdfFieldKind kind, int number)
    {
        var title = kind switch
        {
            PdfFieldKind.CheckBox => "Casilla de verificación",
            PdfFieldKind.ComboBox => "Lista desplegable",
            PdfFieldKind.ListBox => "Lista de opciones",
            PdfFieldKind.PushButton => "Botón",
            _ => "Campo de texto",
        };
        var b = new DialogBuilder(owner, title, 460);
        var name = b.Row("Nombre del campo:", DialogBuilder.Box(kind switch { PdfFieldKind.CheckBox => "Casilla", PdfFieldKind.PushButton => "Botón", PdfFieldKind.ComboBox or PdfFieldKind.ListBox => "Lista", _ => "Texto" } + number));
        TextBox? options = null, label = null;
        ComboBox? action = null;
        CheckBox? multiline = null;
        if (kind is PdfFieldKind.ComboBox or PdfFieldKind.ListBox)
            options = b.Row("Opciones (una por línea):", DialogBuilder.Box("Opción 1\nOpción 2\nOpción 3", multiline: true));
        if (kind == PdfFieldKind.Text) multiline = b.Row("Varias líneas:", new CheckBox());
        if (kind == PdfFieldKind.PushButton)
        {
            label = b.Row("Texto del botón:", DialogBuilder.Box("Limpiar"));
            action = b.Row("Al pulsarlo:", DialogBuilder.Combo(new[] { (PdfButtonAction.ResetForm, "Borrar el formulario"), (PdfButtonAction.Print, "Imprimir"), (PdfButtonAction.None, "Nada") }, PdfButtonAction.ResetForm));
        }
        if (!b.Show(() => name.Text.Trim().Length > 0, "Crear")) return null;
        var list = options?.Text.Replace("\r", "").Split('\n').Select(o => o.Trim()).Where(o => o.Length > 0).ToList() ?? new List<string>();
        return (name.Text.Trim().Replace('.', '_'), list, label?.Text ?? "", action?.SelectedValue is PdfButtonAction a ? a : PdfButtonAction.None, multiline?.IsChecked == true);
    }
}

public static class ProtectDialog
{
    public static PdfProtection? Show(Window? owner)
    {
        var b = new DialogBuilder(owner, "Proteger con contraseña", 480);
        var user = b.Row("Contraseña para abrir:", new PasswordBox { Padding = new Thickness(4, 3, 4, 3) });
        var confirm = b.Row("Repetir contraseña:", new PasswordBox { Padding = new Thickness(4, 3, 4, 3) });
        var owner2 = b.Row("Contraseña de permisos:", new PasswordBox { Padding = new Thickness(4, 3, 4, 3) });
        b.Note("Sin contraseña para abrir, cualquiera puede verlo, pero sólo quien tenga la de permisos puede cambiar lo que no esté permitido.");
        var print = b.Row("Permitir imprimir:", new CheckBox { IsChecked = true });
        var copy = b.Row("Permitir copiar texto:", new CheckBox { IsChecked = true });
        var edit = b.Row("Permitir editar:", new CheckBox { IsChecked = false });
        var comment = b.Row("Permitir comentar y rellenar:", new CheckBox { IsChecked = true });
        bool Validate()
        {
            if (user.Password != confirm.Password)
            {
                DialogBuilder.Error(b.Window, "Las contraseñas para abrir no coinciden.");
                return false;
            }
            if (user.Password.Length == 0 && owner2.Password.Length == 0)
            {
                DialogBuilder.Error(b.Window, "Escriba al menos una contraseña.");
                return false;
            }
            return true;
        }
        if (!b.Show(Validate, "Proteger")) return null;
        return new PdfProtection(user.Password, owner2.Password, print.IsChecked == true, copy.IsChecked == true, edit.IsChecked == true, comment.IsChecked == true, comment.IsChecked == true);
    }
}

/// <summary>Impresión: cada página se dibuja con PDFium a la resolución de la impresora (anotaciones incluidas).</summary>
public static class PdfPrinter
{
    private sealed class Paginator(PdfiumDocument doc) : DocumentPaginator
    {
        public override bool IsPageCountValid => true;
        public override int PageCount => doc.PageCount;
        public override Size PageSize { get; set; } = new(816, 1056);
        public override IDocumentPaginatorSource? Source => null;

        public override DocumentPage GetPage(int pageNumber)
        {
            var size = doc.GetPageSize(pageNumber);
            var page = new Size(size.Width / 0.75, size.Height / 0.75);
            var image = doc.Render(pageNumber, 300 / 72.0, annotations: true, printing: true);
            var visual = new DrawingVisual();
            using (var dc = visual.RenderOpen()) dc.DrawImage(image, new Rect(page));
            return new DocumentPage(visual, page, new Rect(page), new Rect(page));
        }
    }

    public static void Print(Window? owner, PdfiumDocument doc, string title)
    {
        var dialog = new PrintDialog { UserPageRangeEnabled = false };
        var first = doc.GetPageSize(0);
        if (first.Width > first.Height) dialog.PrintTicket.PageOrientation = PageOrientation.Landscape;
        if (dialog.ShowDialog() != true) return;
        try
        {
            dialog.PrintDocument(new Paginator(doc), title);
        }
        catch (PrintingCanceledException)
        {
            // Cancelado en la cola de impresión.
        }
        catch (PrintQueueException ex)
        {
            DialogBuilder.Error(owner, "No se pudo imprimir.\n\n" + ex.Message, "NovaPDF");
        }
    }
}
