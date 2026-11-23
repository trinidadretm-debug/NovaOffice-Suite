using System.Windows;
using System.Windows.Controls;
using NovaOffice.Core.Modules;
using NovaOffice.UI.Dialogs;

namespace NovaOffice.App.Views;

/// <summary>Opciones de "Guardar como PDF / PDF-A", con apartados propios de NovaCalc y NovaSlides.</summary>
public static class PdfExportDialog
{
    public static PdfExportOptions? Ask(Window? owner, string moduleId, bool pdfA, bool hasSelection, string author)
    {
        var b = new DialogBuilder(owner, pdfA ? "Guardar como PDF/A (archivo)" : "Guardar como PDF", 500, 190);
        if (pdfA)
            b.Note("PDF/A-2b conserva el documento para archivo a largo plazo: fuentes incrustadas, perfil de color y metadatos. No admite contraseña.");

        var quality = b.Row("Calidad:", DialogBuilder.Combo(new[]
        {
            (PdfExportQuality.Standard, "Estándar (pantalla y correo)"),
            (PdfExportQuality.High, "Alta (para imprenta)"),
            (PdfExportQuality.Minimum, "Tamaño mínimo"),
        }, PdfExportQuality.Standard));

        var allPages = new RadioButton { Content = "Todas", IsChecked = true, GroupName = "rango", Margin = new Thickness(0, 0, 12, 0), VerticalAlignment = VerticalAlignment.Center };
        var somePages = new RadioButton { Content = "Desde", GroupName = "rango", VerticalAlignment = VerticalAlignment.Center };
        var from = new TextBox { Width = 44, Margin = new Thickness(6, 0, 6, 0), Text = "1", Padding = new Thickness(3, 2, 3, 2) };
        var to = new TextBox { Width = 44, Margin = new Thickness(6, 0, 0, 0), Text = "1", Padding = new Thickness(3, 2, 3, 2) };
        from.GotFocus += (_, _) => somePages.IsChecked = true;
        to.GotFocus += (_, _) => somePages.IsChecked = true;
        var range = new StackPanel { Orientation = Orientation.Horizontal };
        range.Children.Add(allPages);
        range.Children.Add(somePages);
        range.Children.Add(from);
        range.Children.Add(new TextBlock { Text = "hasta", VerticalAlignment = VerticalAlignment.Center });
        range.Children.Add(to);
        b.Row(moduleId == KnownModules.SlidesId ? "Diapositivas:" : "Páginas:", range);

        ComboBox? scope = null, layout = null, perPage = null;
        CheckBox? fit = null, landscape = null;
        if (moduleId == KnownModules.CalcId)
        {
            scope = b.Row("Publicar:", DialogBuilder.Combo(new[]
            {
                ("sheet", "Hoja actual"),
                ("workbook", "Todas las hojas"),
                ("selection", "Selección"),
            }, "sheet"));
            if (!hasSelection) ((List<DialogBuilder.Option>)scope.ItemsSource).RemoveAt(2);
            fit = b.Row("Ajustar a una página:", new CheckBox());
            landscape = b.Row("Horizontal:", new CheckBox());
        }
        if (moduleId == KnownModules.SlidesId)
        {
            layout = b.Row("Publicar:", DialogBuilder.Combo(new[]
            {
                ("slides", "Diapositivas"),
                ("notes", "Diapositivas con notas"),
                ("handouts", "Documento para el público"),
            }, "slides"));
            perPage = b.Row("Diapositivas por página:", DialogBuilder.Combo(new[] { (1, "1"), (2, "2"), (3, "3"), (4, "4"), (6, "6"), (9, "9") }, 6));
            perPage.IsEnabled = false;
            layout.SelectionChanged += (_, _) => perPage.IsEnabled = (string)layout.SelectedValue == "handouts";
        }

        var bookmarks = b.Row(moduleId switch
        {
            KnownModules.WriterId => "Marcadores desde los títulos:",
            KnownModules.CalcId => "Un marcador por hoja:",
            _ => "Un marcador por diapositiva:",
        }, new CheckBox { IsChecked = true });
        CheckBox? links = null, comments = null;
        if (moduleId == KnownModules.WriterId)
        {
            links = b.Row("Mantener hipervínculos:", new CheckBox { IsChecked = true });
            comments = b.Row("Incluir comentarios:", new CheckBox());
        }

        PasswordBox? user = null, owner2 = null;
        CheckBox? allowPrint = null, allowCopy = null, allowEdit = null;
        if (!pdfA)
        {
            user = b.Row("Contraseña para abrir:", new PasswordBox { Padding = new Thickness(4, 3, 4, 3) });
            owner2 = b.Row("Contraseña de permisos:", new PasswordBox { Padding = new Thickness(4, 3, 4, 3) });
            var perms = new StackPanel { Orientation = Orientation.Horizontal };
            allowPrint = new CheckBox { Content = "Imprimir", IsChecked = true, Margin = new Thickness(0, 0, 12, 0) };
            allowCopy = new CheckBox { Content = "Copiar", IsChecked = true, Margin = new Thickness(0, 0, 12, 0) };
            allowEdit = new CheckBox { Content = "Editar", IsChecked = true };
            perms.Children.Add(allowPrint);
            perms.Children.Add(allowCopy);
            perms.Children.Add(allowEdit);
            b.Row("Permitir:", perms);
            b.Note("Los permisos sólo se aplican si se indica alguna contraseña.");
        }
        var open = b.Row("Abrir en NovaPDF al terminar:", new CheckBox { IsChecked = true });

        int? fromPage = null, toPage = null;
        bool Validate()
        {
            fromPage = toPage = null;
            if (somePages.IsChecked != true) return true;
            if (int.TryParse(from.Text, out var f) && int.TryParse(to.Text, out var t) && f >= 1 && t >= f)
            {
                fromPage = f;
                toPage = t;
                return true;
            }
            DialogBuilder.Error(b.Window, "Escriba un intervalo válido, por ejemplo desde 1 hasta 3.");
            return false;
        }
        if (!b.Show(Validate, "Guardar")) return null;

        return new PdfExportOptions
        {
            PdfA = pdfA,
            Quality = (PdfExportQuality)quality.SelectedValue,
            FromPage = fromPage,
            ToPage = toPage,
            Bookmarks = bookmarks.IsChecked == true,
            Hyperlinks = links?.IsChecked != false,
            Comments = comments?.IsChecked == true,
            UserPassword = user?.Password ?? "",
            OwnerPassword = owner2?.Password ?? "",
            AllowPrint = allowPrint?.IsChecked != false,
            AllowCopy = allowCopy?.IsChecked != false,
            AllowEdit = allowEdit?.IsChecked != false,
            OpenInNovaPdf = open.IsChecked == true,
            Author = author,
            CalcScope = scope?.SelectedValue as string ?? "sheet",
            CalcFitToPage = fit?.IsChecked == true,
            CalcLandscape = landscape?.IsChecked == true,
            SlidesLayout = layout?.SelectedValue as string ?? "slides",
            HandoutsPerPage = perPage?.SelectedValue as int? ?? 6,
        };
    }
}
