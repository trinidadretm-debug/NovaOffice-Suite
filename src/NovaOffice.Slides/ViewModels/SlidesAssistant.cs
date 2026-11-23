using System.Text;
using NovaOffice.Core.Modules;
using NovaOffice.Slides.Engine;

namespace NovaOffice.Slides.ViewModels;

/// <summary>
/// El asistente de IA en NovaSlides: textos de las diapositivas y notas, crear diapositivas desde un
/// esquema y redactar notas del orador. Cada cambio es un paso de deshacer (<see cref="SlidesViewModel.Commit"/>).
/// </summary>
public sealed class SlidesAssistant(SlidesViewModel vm) : IAssistantTarget, IPresentationAssistantTarget
{
    private List<(TextParagraph? Paragraph, Slide? Notes)>? _segments;

    private Presentation Presentation => vm.Presentation;

    private ShapeElement? SelectedShape
    {
        get
        {
            vm.CommitPendingEdits();
            return vm.Canvas.Selection.OfType<ShapeElement>().FirstOrDefault(s => !s.IsLine);
        }
    }

    public bool HasTextSelection => SelectedShape is { } s && !s.Text.IsEmpty;
    public bool CanReplaceSelection => SelectedShape is not null;

    public string GetSelectedText() => SelectedShape?.Text.PlainText ?? CurrentSlideText;

    private static IEnumerable<TextBody> Bodies(Slide slide)
    {
        foreach (var e in slide.AllElements())
        {
            if (e is ShapeElement shape && !shape.IsLine) yield return shape.Text;
            else if (e is TableElement table)
                foreach (var row in table.Rows)
                foreach (var cell in row)
                    yield return cell.Text;
        }
    }

    private static string SlideText(Slide slide)
    {
        var sb = new StringBuilder();
        foreach (var body in Bodies(slide))
        {
            var text = body.PlainText.Trim();
            if (text.Length > 0) sb.AppendLine(text);
        }
        return sb.ToString();
    }

    public string CurrentSlideText
    {
        get
        {
            vm.CommitPendingEdits();
            return SlideText(vm.CurrentSlide);
        }
    }

    public string GetDocumentText(int maxChars)
    {
        vm.CommitPendingEdits();
        var sb = new StringBuilder();
        for (var i = 0; i < Presentation.Slides.Count; i++)
        {
            var slide = Presentation.Slides[i];
            sb.AppendLine($"Diapositiva {i + 1}:").Append(SlideText(slide));
            if (slide.Notes.Trim().Length > 0) sb.AppendLine("Notas: " + slide.Notes.Trim());
            sb.AppendLine();
            if (sb.Length > maxChars) break;
        }
        return sb.Length > maxChars ? sb.ToString(0, maxChars) : sb.ToString();
    }

    private static List<TextParagraph> Paragraphs(string text, TextParagraph? template)
    {
        var list = new List<TextParagraph>();
        foreach (var line in text.Replace("\r", "").Split('\n'))
        {
            var trimmed = line.TrimEnd();
            var bullet = trimmed.TrimStart().StartsWith("- ") || trimmed.TrimStart().StartsWith("• ");
            var content = bullet ? trimmed.TrimStart()[2..] : trimmed;
            var p = TextParagraph.Of(content, template?.Align ?? TextAlign.Left, bullet ? BulletKind.Bullet : template?.Bullet ?? BulletKind.None);
            if (template?.Runs.FirstOrDefault() is { } run && p.Runs.Count > 0)
            {
                var styled = run.Clone();
                styled.Text = content;
                p.Runs[0] = styled;
            }
            list.Add(p);
        }
        return list;
    }

    public void InsertText(string text)
    {
        var shape = SelectedShape;
        vm.Commit("Insertar texto de la IA", () =>
        {
            if (shape is not null)
            {
                var template = shape.Text.Paragraphs.LastOrDefault();
                if (shape.Text.IsEmpty) shape.Text.Paragraphs.Clear();
                shape.Text.Paragraphs.AddRange(Paragraphs(text, template));
            }
            else
            {
                var box = SlideFactory.TextBox(60, Presentation.SlideHeight * 0.25, Presentation.SlideWidth - 120, Presentation.SlideHeight * 0.5);
                box.Text.Paragraphs.Clear();
                box.Text.Paragraphs.AddRange(Paragraphs(text, null));
                box.Id = vm.CurrentSlide.NextElementId();
                vm.CurrentSlide.Elements.Add(box);
            }
        });
    }

    public void ReplaceSelection(string text)
    {
        var shape = SelectedShape ?? throw new InvalidOperationException("Seleccione primero un cuadro de texto.");
        vm.Commit("Reemplazar con texto de la IA", () =>
        {
            var template = shape.Text.Paragraphs.FirstOrDefault();
            shape.Text.Paragraphs = Paragraphs(text, template);
        });
    }

    private IEnumerable<Slide> Scope(bool selectionOnly) => selectionOnly ? new[] { vm.CurrentSlide } : Presentation.Slides;

    public int ApplyCorrections(IReadOnlyList<TextCorrection> corrections, bool selectionOnly)
    {
        vm.CommitPendingEdits();
        var applied = 0;
        vm.Commit("Correcciones de la IA", () =>
        {
            foreach (var correction in corrections)
            {
                var done = false;
                foreach (var slide in Scope(selectionOnly))
                {
                    foreach (var run in Bodies(slide).SelectMany(b => b.Paragraphs).SelectMany(p => p.Runs))
                    {
                        var index = run.Text.IndexOf(correction.Original, StringComparison.Ordinal);
                        if (index < 0) continue;
                        run.Text = run.Text[..index] + correction.Replacement + run.Text[(index + correction.Original.Length)..];
                        done = true;
                        break;
                    }
                    if (!done && slide.Notes.Contains(correction.Original, StringComparison.Ordinal))
                    {
                        var i = slide.Notes.IndexOf(correction.Original, StringComparison.Ordinal);
                        slide.Notes = slide.Notes[..i] + correction.Replacement + slide.Notes[(i + correction.Original.Length)..];
                        done = true;
                    }
                    if (done) break;
                }
                if (done) applied++;
            }
        });
        vm.ReloadNotes();
        return applied;
    }

    public IReadOnlyList<string> GetTranslationSegments(bool selectionOnly)
    {
        vm.CommitPendingEdits();
        _segments = new();
        var result = new List<string>();
        foreach (var slide in Scope(selectionOnly))
        {
            foreach (var paragraph in Bodies(slide).SelectMany(b => b.Paragraphs))
            {
                if (paragraph.PlainText.Trim().Length == 0) continue;
                _segments.Add((paragraph, null));
                result.Add(AssistantSegments.Encode(paragraph.Runs.Select(r => r.Text).ToList()));
            }
            if (slide.Notes.Trim().Length > 0)
            {
                _segments.Add((null, slide));
                result.Add(slide.Notes);
            }
        }
        return result;
    }

    public void ApplyTranslation(IReadOnlyList<string> translated, bool selectionOnly)
    {
        if (_segments is null || _segments.Count != translated.Count) throw new InvalidOperationException("La presentación cambió durante la traducción. Vuelva a traducir.");
        var segments = _segments;
        vm.Commit("Traducir", () =>
        {
            for (var i = 0; i < segments.Count; i++)
            {
                var (paragraph, notes) = segments[i];
                if (notes is not null)
                {
                    notes.Notes = AssistantSegments.Strip(translated[i]);
                    continue;
                }
                var parts = AssistantSegments.Decode(translated[i], paragraph!.Runs.Count);
                for (var k = 0; k < paragraph.Runs.Count; k++) paragraph.Runs[k].Text = parts[k];
            }
        });
        vm.ReloadNotes();
        _segments = null;
    }

    public void SetCurrentSlideNotes(string notes)
    {
        vm.CommitPendingEdits();
        var slide = vm.CurrentSlide;
        vm.Commit("Notas del orador (IA)", () => slide.Notes = notes.Trim());
        vm.ReloadNotes();
    }

    /// <summary>Añade las diapositivas propuestas (la primera como portada). Una presentación nueva vacía se sustituye.</summary>
    public void AddSlides(IReadOnlyList<OutlineSlide> slides)
    {
        if (slides.Count == 0) return;
        vm.CommitPendingEdits();
        var replaceEmpty = Presentation.Slides.Count == 1 && Presentation.Slides[0].AllElements().OfType<ShapeElement>().All(s => s.Text.IsEmpty);
        var firstNew = replaceEmpty ? 0 : Presentation.Slides.Count;
        vm.Commit("Crear diapositivas con IA", () =>
        {
            if (replaceEmpty) Presentation.Slides.Clear();
            for (var i = 0; i < slides.Count; i++)
            {
                var source = slides[i];
                var cover = i == 0 && (replaceEmpty || Presentation.Slides.Count == 0);
                var slide = SlideFactory.Create(Presentation, cover ? SlideLayout.Title : SlideLayout.TitleAndContent);
                var shapes = slide.Elements.OfType<ShapeElement>().ToList();
                if (shapes.FirstOrDefault(s => s.Role is PlaceholderRole.Title or PlaceholderRole.CenteredTitle) is { } title)
                    title.Text = TextBody.Of(source.Title, title.Text.Paragraphs.FirstOrDefault()?.Align ?? TextAlign.Left);
                if (cover)
                {
                    if (shapes.FirstOrDefault(s => s.Role == PlaceholderRole.Subtitle) is { } subtitle)
                        subtitle.Text = TextBody.Of(string.Join(" · ", source.Bullets), TextAlign.Center);
                }
                else if (shapes.FirstOrDefault(s => s.Role == PlaceholderRole.Body) is { } body)
                {
                    body.Text.Paragraphs = source.Bullets.Select(b => TextParagraph.Of(b, TextAlign.Left, BulletKind.Bullet)).ToList();
                }
                slide.Notes = source.Notes;
                Presentation.Slides.Add(slide);
            }
        });
        vm.GoToCommand.Execute(firstNew);
    }
}
