using System.Windows;
using System.Windows.Documents;
using System.Windows.Media;
using NovaOffice.Slides.Engine;
using NovaOffice.Slides.Rendering;

namespace NovaOffice.Slides.Views;

/// <summary>
/// Convierte el texto de una forma en un FlowDocument editable (con viñetas reales y el formato de cada
/// fragmento) y lo devuelve al modelo al terminar de editar, conservando los colores del tema.
/// </summary>
public static class FlowConvert
{
    private const double Indent = 22.5;

    public sealed record Context(PlaceholderRole Role, SlideTheme Theme, string DefaultColor, bool ForceBold);

    public static void Load(FlowDocument doc, TextBody body, Context ctx)
    {
        var heading = TextDefaults.IsHeading(ctx.Role);
        doc.Blocks.Clear();
        doc.PagePadding = new Thickness(0);
        doc.FontFamily = SlideRenderer.Font(heading ? ctx.Theme.MajorFont : ctx.Theme.MinorFont);
        doc.FontSize = TextDefaults.Size(ctx.Role);
        doc.Foreground = SlideRenderer.Brush(ctx.Theme, ctx.DefaultColor);
        doc.Background = Brushes.Transparent;
        doc.TextAlignment = TextAlignment.Left;
        doc.IsHyphenationEnabled = false;
        doc.IsOptimalParagraphEnabled = false;

        List? list = null;
        var paragraphs = body.Paragraphs.Count > 0 ? body.Paragraphs : new List<TextParagraph> { new() };
        for (var i = 0; i < paragraphs.Count; i++)
        {
            var p = paragraphs[i];
            var para = new Paragraph
            {
                Margin = new Thickness(p.Bullet == BulletKind.None ? p.Level * Indent : 0, i == 0 ? 0 : p.SpaceBefore + (ctx.Role == PlaceholderRole.Body ? TextDefaults.Size(ctx.Role, p.Level) * 0.2 : 0), 0, 0),
                TextAlignment = p.Align switch { TextAlign.Center => TextAlignment.Center, TextAlign.Right => TextAlignment.Right, TextAlign.Justify => TextAlignment.Justify, _ => TextAlignment.Left },
                FontSize = TextDefaults.Size(ctx.Role, p.Level),
                Tag = Template(p),
            };
            if (Math.Abs(p.LineSpacing - 1) > 0.01 || heading)
            {
                para.LineStackingStrategy = LineStackingStrategy.BlockLineHeight;
                para.LineHeight = Math.Max(1, TextDefaults.Size(ctx.Role, p.Level) * 1.2 * p.LineSpacing * (heading ? 0.9 : 1));
            }
            var first = p.Runs.FirstOrDefault();
            if (ctx.ForceBold || first?.Bold == true && p.Runs.All(r => r.Text.Length == 0)) para.FontWeight = FontWeights.Bold;
            if (first is not null && p.Runs.All(r => r.Text.Length == 0))
            {
                if (first.Size is { } s) para.FontSize = s;
                if (first.Color is not null) para.Foreground = SlideRenderer.Brush(ctx.Theme, first.Color);
                if (first.Font is not null) para.FontFamily = SlideRenderer.Font(first.Font);
            }
            foreach (var run in p.Runs) AddRun(para, run, p.Level, ctx, heading);

            if (p.Bullet == BulletKind.None)
            {
                list = null;
                doc.Blocks.Add(para);
                continue;
            }
            var marker = p.Bullet == BulletKind.Number ? TextMarkerStyle.Decimal : TextMarkerStyle.Disc;
            if (list is null || list.MarkerStyle != marker || (int)list.Tag != p.Level)
            {
                list = new List { MarkerStyle = marker, Tag = p.Level, Margin = new Thickness(p.Level * Indent, 0, 0, 0), Padding = new Thickness(Indent, 0, 0, 0) };
                doc.Blocks.Add(list);
            }
            list.ListItems.Add(new ListItem(para));
        }
    }

    private static TextParagraph Template(TextParagraph p) => new() { Align = p.Align, Bullet = p.Bullet, Level = p.Level, LineSpacing = p.LineSpacing, SpaceBefore = p.SpaceBefore };

    private static void AddRun(Paragraph para, TextRun run, int level, Context ctx, bool heading)
    {
        var pieces = run.Text.Split('\v');
        for (var i = 0; i < pieces.Length; i++)
        {
            if (i > 0) para.Inlines.Add(new LineBreak());
            if (pieces[i].Length == 0) continue;
            var r = new Run(pieces[i])
            {
                Tag = run,
                FontSize = run.Size ?? TextDefaults.Size(ctx.Role, level),
                FontFamily = SlideRenderer.Font(run.Font ?? (heading ? ctx.Theme.MajorFont : ctx.Theme.MinorFont)),
                Foreground = SlideRenderer.Brush(ctx.Theme, run.Color ?? ctx.DefaultColor),
                FontWeight = run.Bold || ctx.ForceBold ? FontWeights.Bold : FontWeights.Normal,
                FontStyle = run.Italic ? FontStyles.Italic : FontStyles.Normal,
            };
            if (run.Underline || run.Strike)
            {
                var d = new TextDecorationCollection();
                if (run.Underline) d.Add(TextDecorations.Underline);
                if (run.Strike) d.Add(TextDecorations.Strikethrough);
                r.TextDecorations = d;
            }
            para.Inlines.Add(r);
        }
    }

    public static TextBody Save(FlowDocument doc, TextBody original, Context ctx)
    {
        var body = original.Clone();
        body.Paragraphs = new List<TextParagraph>();
        foreach (var block in doc.Blocks) SaveBlock(block, body.Paragraphs, ctx, BulletKind.None, 0);
        if (body.Paragraphs.Count == 0) body.Paragraphs.Add(new TextParagraph());
        return body;
    }

    private static void SaveBlock(Block block, List<TextParagraph> output, Context ctx, BulletKind bullet, int listLevel)
    {
        switch (block)
        {
            case Paragraph para:
                output.Add(SaveParagraph(para, ctx, bullet, listLevel));
                break;
            case List list:
                var kind = list.MarkerStyle is TextMarkerStyle.None ? BulletKind.None
                    : list.MarkerStyle is TextMarkerStyle.Disc or TextMarkerStyle.Circle or TextMarkerStyle.Square or TextMarkerStyle.Box ? BulletKind.Bullet : BulletKind.Number;
                var level = list.Tag is int l ? l : (int)Math.Round(list.Margin.Left / Indent);
                foreach (var item in list.ListItems)
                foreach (var inner in item.Blocks)
                    SaveBlock(inner, output, ctx, kind, inner is List ? level + 1 : level);
                break;
            case Section section:
                foreach (var inner in section.Blocks) SaveBlock(inner, output, ctx, bullet, listLevel);
                break;
        }
    }

    private static TextParagraph SaveParagraph(Paragraph para, Context ctx, BulletKind bullet, int listLevel)
    {
        var template = para.Tag as TextParagraph;
        var level = bullet != BulletKind.None ? listLevel : template?.Bullet == BulletKind.None && template is not null ? template.Level : (int)Math.Round(para.Margin.Left / Indent);
        var p = new TextParagraph
        {
            Align = para.TextAlignment switch { TextAlignment.Center => TextAlign.Center, TextAlignment.Right => TextAlign.Right, TextAlignment.Justify => TextAlign.Justify, _ => TextAlign.Left },
            Bullet = bullet,
            Level = Math.Clamp(level, 0, 4),
            LineSpacing = template?.LineSpacing ?? 1,
            SpaceBefore = template?.SpaceBefore ?? 0,
        };
        foreach (var inline in para.Inlines) SaveInline(inline, p, ctx);
        if (p.Runs.Count == 0)
        {
            // Párrafo vacío: se conserva su formato para que lo que se escriba después lo herede.
            var probe = new TextRun
            {
                Bold = para.FontWeight.ToOpenTypeWeight() >= 600 && !ctx.ForceBold,
                Size = Math.Abs(para.FontSize - TextDefaults.Size(ctx.Role, p.Level)) < 0.05 ? null : Math.Round(para.FontSize, 1),
            };
            if (probe.Bold || probe.Size is not null) p.Runs.Add(probe);
        }
        return p;
    }

    private static void SaveInline(Inline inline, TextParagraph p, Context ctx)
    {
        switch (inline)
        {
            case Run run:
                if (run.Text.Length == 0) return;
                Append(p, ReadRun(run, run.Text, p.Level, ctx));
                break;
            case LineBreak lb:
                var last = p.Runs.LastOrDefault();
                if (last is null) p.Runs.Add(new TextRun { Text = "\v" });
                else last.Text += "\v";
                break;
            case Span span:
                foreach (var child in span.Inlines) SaveInline(child, p, ctx);
                break;
        }
    }

    private static void Append(TextParagraph p, TextRun run)
    {
        if (p.Runs.Count > 0 && p.Runs[^1].SameFormat(run)) p.Runs[^1].Text += run.Text;
        else p.Runs.Add(run);
    }

    private static TextRun ReadRun(Run run, string text, int level, Context ctx)
    {
        var heading = TextDefaults.IsHeading(ctx.Role);
        var original = run.Tag as TextRun;
        var result = new TextRun
        {
            Text = text,
            Bold = run.FontWeight.ToOpenTypeWeight() >= 600 && !ctx.ForceBold,
            Italic = run.FontStyle == FontStyles.Italic,
        };
        for (DependencyObject? e = run; e is Inline inline; e = inline.Parent)
        {
            if (inline.TextDecorations is { Count: > 0 } d)
            {
                result.Underline |= d.Any(x => x.Location == TextDecorationLocation.Underline);
                result.Strike |= d.Any(x => x.Location == TextDecorationLocation.Strikethrough);
            }
        }
        var size = Math.Round(run.FontSize, 1);
        result.Size = Math.Abs(size - TextDefaults.Size(ctx.Role, level)) < 0.05 ? null : size;

        var family = run.FontFamily.Source.Split(',')[0].Trim();
        var themeFont = heading ? ctx.Theme.MajorFont : ctx.Theme.MinorFont;
        result.Font = string.Equals(family, themeFont, StringComparison.OrdinalIgnoreCase) ? null : family;

        if (run.Foreground is SolidColorBrush brush)
        {
            var hex = $"#{brush.Color.R:X2}{brush.Color.G:X2}{brush.Color.B:X2}";
            if (original?.Color is { } token && ctx.Theme.Resolve(token) == hex) result.Color = token;
            else if (ctx.Theme.Resolve(ctx.DefaultColor) == hex) result.Color = null;
            else result.Color = hex;
        }
        return result;
    }
}
