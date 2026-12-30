using System.Windows;
using System.Windows.Controls;
using NovaOffice.UI.Dialogs;
using NovaOffice.Writer.Model;

namespace NovaOffice.Writer.Views;

/// <summary>Diálogos de fuentes bibliográficas y de campos de correspondencia.</summary>
public static class ReferenceDialogs
{
    private static string Describe(BibliographySource s) => $"{s.Citation}  {s.Title}";

    public static BibliographySource? PickSource(Window? owner, IReadOnlyList<BibliographySource> sources)
    {
        var b = new DialogBuilder(owner, "Insertar cita", 520, 90);
        var list = b.Full(new ListBox { Height = 200, ItemsSource = sources.Select(Describe).ToList(), SelectedIndex = 0 });
        b.Note("Para añadir una fuente nueva use Referencias › Fuentes.");
        return b.Show(() => list.SelectedIndex >= 0, "Insertar") ? sources[list.SelectedIndex] : null;
    }

    public static string? PickField(Window? owner, IReadOnlyList<string> fields)
    {
        var b = new DialogBuilder(owner, "Insertar campo", 380, 90);
        var list = b.Full(new ListBox { Height = 200, ItemsSource = fields, SelectedIndex = 0 });
        return b.Show(() => list.SelectedIndex >= 0, "Insertar") ? fields[list.SelectedIndex] : null;
    }

    public static BibliographySource? EditSource(Window? owner, BibliographySource? current, IEnumerable<BibliographySource> existing)
    {
        var b = new DialogBuilder(owner, current is null ? "Nueva fuente" : "Modificar fuente", 520, 150);
        var kind = b.Row("Tipo:", DialogBuilder.Combo(new[] { (SourceKind.Book, "Libro"), (SourceKind.Article, "Artículo de revista"), (SourceKind.Website, "Sitio web"), (SourceKind.Report, "Informe") }, current?.Kind ?? SourceKind.Book));
        var authors = b.Row("Autores:", DialogBuilder.Box(current?.Authors ?? ""));
        b.Note("Apellido, Nombre. Si son varios, sepárelos con punto y coma: Pérez, Ana; Gómez, Luis.");
        var title = b.Row("Título:", DialogBuilder.Box(current?.Title ?? ""));
        var year = b.Row("Año:", DialogBuilder.Box(current?.Year ?? ""));
        var publisher = b.Row("Editorial, revista o sitio:", DialogBuilder.Box(current?.Publisher ?? ""));
        var city = b.Row("Ciudad:", DialogBuilder.Box(current?.City ?? ""));
        var url = b.Row("Dirección web:", DialogBuilder.Box(current?.Url ?? ""));
        if (!b.Show(() =>
            {
                if (title.Text.Trim().Length > 0) return true;
                DialogBuilder.Error(b.Window, "Escriba el título de la fuente.", "NovaWriter");
                return false;
            })) return null;
        var key = current?.Key ?? BibliographySource.MakeKey(authors.Text, title.Text, year.Text.Trim(), existing.Select(s => s.Key));
        return new BibliographySource(key, (SourceKind)kind.SelectedValue, authors.Text.Trim(), title.Text.Trim(), year.Text.Trim(), publisher.Text.Trim(), city.Text.Trim(), url.Text.Trim());
    }

    /// <summary>Administrador de fuentes. Devuelve la lista nueva, o null si se canceló.</summary>
    public static List<BibliographySource>? Sources(Window? owner, IEnumerable<BibliographySource> current)
    {
        var sources = current.ToList();
        var b = new DialogBuilder(owner, "Fuentes", 600, 90);
        var list = b.Full(new ListBox { Height = 220 });
        void Reload(int select = -1)
        {
            list.ItemsSource = sources.Select(Describe).ToList();
            list.SelectedIndex = select;
        }
        var buttons = b.Full(new WrapPanel());
        void Button(string text, Action action)
        {
            var button = new Button { Content = text, Padding = new Thickness(10, 4, 10, 4), Margin = new Thickness(0, 0, 6, 6) };
            button.Click += (_, _) => action();
            buttons.Children.Add(button);
        }
        void Edit()
        {
            var i = list.SelectedIndex;
            if (i < 0 || EditSource(b.Window, sources[i], sources) is not { } changed) return;
            sources[i] = changed;
            Reload(i);
        }
        Button("Nueva…", () =>
        {
            if (EditSource(b.Window, null, sources) is not { } added) return;
            sources.Add(added);
            Reload(sources.Count - 1);
        });
        Button("Modificar…", Edit);
        Button("Quitar", () => { if (list.SelectedIndex >= 0) { sources.RemoveAt(list.SelectedIndex); Reload(); } });
        list.MouseDoubleClick += (_, _) => Edit();
        b.Note("Al aceptar se actualizan las citas y la bibliografía del documento.");
        Reload();
        return b.Show() ? sources : null;
    }
}
