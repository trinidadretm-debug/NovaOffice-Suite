using System.Collections.ObjectModel;
using System.Net.Http;
using System.Windows;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using NovaOffice.AI;
using NovaOffice.Core.Modules;

namespace NovaOffice.App.Assistant;

public sealed record WritingOption(WritingAction Action, string Label, bool NeedsText);

public sealed partial class CorrectionItem : ObservableObject
{
    public CorrectionItem(TextCorrection correction) => Correction = correction;
    public TextCorrection Correction { get; }
    [ObservableProperty] private bool _accepted = true;
}

public sealed record ChatLine(string Role, string Text)
{
    public bool IsUser => Role == "user";
    public string Who => IsUser ? "Usted" : "Asistente";
}

public sealed record SourceDocument(string Name, Func<int, string> Text);

/// <summary>
/// Panel del asistente de IA. Regla de oro: el documento sólo cambia cuando el usuario pulsa
/// Insertar, Reemplazar o Aplicar; cada uno es un paso que se deshace con Ctrl+Z.
/// </summary>
public sealed partial class AssistantViewModel : ObservableObject
{
    private readonly AiTasks _tasks;
    private readonly Action _openSettings;
    private readonly Func<IReadOnlyList<SourceDocument>> _openDocuments;
    private CancellationTokenSource? _cts;
    private WritingAction _lastAction;
    private string _lastSource = "";
    private bool _lastSourceWasSelection;

    public AssistantViewModel(AiTasks tasks, Action openSettings, Func<IReadOnlyList<SourceDocument>> openDocuments)
    {
        _tasks = tasks;
        _openSettings = openSettings;
        _openDocuments = openDocuments;
        _targetLanguage = tasks.Service.Settings.AiTranslateTo is { Length: > 0 } lang && AiTasks.Languages.Contains(lang) ? lang : "Inglés";
    }

    public static IReadOnlyList<WritingOption> WritingOptions { get; } = new[]
    {
        new WritingOption(WritingAction.Draft, "Crear un borrador", false),
        new WritingOption(WritingAction.Continue, "Continuar el texto", true),
        new WritingOption(WritingAction.Summarize, "Resumir", true),
        new WritingOption(WritingAction.Expand, "Ampliar", true),
        new WritingOption(WritingAction.Formal, "Tono formal", true),
        new WritingOption(WritingAction.Friendly, "Tono amigable", true),
        new WritingOption(WritingAction.Persuasive, "Tono persuasivo", true),
        new WritingOption(WritingAction.Outline, "Crear un esquema", false),
    };

    public IReadOnlyList<string> Languages => AiTasks.Languages;

    // ───────────────────────────── Estado ─────────────────────────────

    [ObservableProperty] private IAssistantTarget? _target;
    [ObservableProperty] private string _documentName = "";
    [ObservableProperty] private string _moduleId = "";
    [ObservableProperty] private int _selectedTab;
    [ObservableProperty] private bool _isBusy;
    [ObservableProperty] private string _statusText = "Comprobando el modelo…";
    [ObservableProperty] private bool _isAvailable;
    [ObservableProperty] private string _errorMessage = "";
    [ObservableProperty] private string _infoMessage = "";

    public bool HasTarget => Target is not null;
    public bool IsCalc => ModuleId == KnownModules.CalcId && Target is IFormulaAssistantTarget;
    public bool IsSlides => ModuleId == KnownModules.SlidesId && Target is IPresentationAssistantTarget;
    public bool HasModuleTab => IsCalc || IsSlides;
    public string ModuleTabHeader => IsCalc ? "Fórmulas" : "Diapositivas";
    public bool CanReplace => Target?.CanReplaceSelection == true;
    public string InsertLabel => Target is IPdfAssistantTarget ? "Guardar como nota" : "Insertar";

    partial void OnTargetChanged(IAssistantTarget? value)
    {
        OnPropertyChanged(nameof(HasTarget));
        OnPropertyChanged(nameof(IsCalc));
        OnPropertyChanged(nameof(IsSlides));
        OnPropertyChanged(nameof(HasModuleTab));
        OnPropertyChanged(nameof(ModuleTabHeader));
        OnPropertyChanged(nameof(CanReplace));
        OnPropertyChanged(nameof(InsertLabel));
        Suggestions.Clear();
        _pendingTranslation = null;
        PendingTranslationText = "";
    }

    partial void OnModuleIdChanged(string value) => OnTargetChanged(Target);

    public void SetTarget(IAssistantTarget? target, string moduleId, string documentName)
    {
        if (ReferenceEquals(target, Target) && moduleId == ModuleId) return;
        ModuleId = moduleId;
        DocumentName = documentName;
        Target = target;
        if (SelectedTab == 4 && !HasModuleTab) SelectedTab = 0;
    }

    [RelayCommand]
    public async Task RefreshStatus()
    {
        var status = await _tasks.Service.CheckAsync();
        IsAvailable = status.Available;
        StatusText = status.Available ? (_tasks.Service.IsLocal ? "🟢 " : "☁ ") + status.Message : "⚪ " + status.Message;
    }

    [RelayCommand]
    private void OpenSettings() => _openSettings();

    [RelayCommand]
    private void Cancel() => _cts?.Cancel();

    /// <summary>Ejecuta una tarea con cancelación y mensajes de error claros.</summary>
    private async Task Run(Func<CancellationToken, Task> work)
    {
        if (IsBusy) return;
        _cts = new CancellationTokenSource();
        IsBusy = true;
        ErrorMessage = "";
        InfoMessage = "";
        try
        {
            await work(_cts.Token);
        }
        catch (AiUnavailableException ex)
        {
            ErrorMessage = ex.Message;
            IsAvailable = false;
        }
        catch (OperationCanceledException) when (_cts?.IsCancellationRequested == true)
        {
            InfoMessage = "Cancelado.";
        }
        catch (Exception ex) when (ex is HttpRequestException or IOException or OperationCanceledException)
        {
            // Conexión cortada a mitad de la respuesta o tiempo de espera agotado.
            ErrorMessage = "Se perdió la conexión con el modelo mientras respondía. Compruebe que Ollama o LM Studio siguen abiertos y vuelva a intentarlo.";
            IsAvailable = false;
        }
        catch (Exception ex) when (ex is InvalidOperationException or NotSupportedException or ArgumentException)
        {
            ErrorMessage = ex.Message;
        }
        finally
        {
            IsBusy = false;
            _cts.Dispose();
            _cts = null;
        }
    }

    private string SourceText(out bool fromSelection, int max = 12000)
    {
        fromSelection = Target?.HasTextSelection == true;
        if (Target is null) return "";
        return fromSelection ? Target.GetSelectedText() : Target.GetDocumentText(max);
    }

    /// <summary>Pestañas «IA» de los módulos: abre el panel en la tarea pedida.</summary>
    public async Task StartAsync(string action)
    {
        switch (action)
        {
            case "draft":
                SelectedTab = 0;
                SelectedWriting = WritingOptions[0];
                break;
            case "summarize":
            case "summarize-document":
                SelectedTab = 0;
                SelectedWriting = WritingOptions.First(o => o.Action == WritingAction.Summarize);
                await GenerateWriting();
                break;
            case "proofread":
                SelectedTab = 1;
                await Review();
                break;
            case "translate":
                SelectedTab = 2;
                TranslateSelectionOnly = Target?.HasTextSelection == true;
                break;
            case "translate-document":
                SelectedTab = 2;
                TranslateSelectionOnly = false;
                break;
            case "chat":
                SelectedTab = 3;
                break;
            case "formula":
                SelectedTab = 4;
                break;
            case "explain":
                SelectedTab = 4;
                await ExplainFormula();
                break;
            case "analyze":
                SelectedTab = 4;
                await AnalyzeData();
                break;
            case "slides":
                SelectedTab = 4;
                break;
            case "notes":
                SelectedTab = 4;
                await GenerateNotes();
                break;
        }
    }

    // ───────────────────────────── Redactar ─────────────────────────────

    [ObservableProperty] private WritingOption _selectedWriting = WritingOptions[0];
    [ObservableProperty] private string _instruction = "";
    [ObservableProperty] private string _output = "";

    [RelayCommand]
    private Task GenerateWriting() => Run(async ct =>
    {
        var action = SelectedWriting.Action;
        var source = SelectedWriting.NeedsText || action == WritingAction.Outline ? SourceText(out _lastSourceWasSelection) : "";
        if (SelectedWriting.NeedsText && source.Trim().Length == 0) throw new InvalidOperationException("Seleccione un texto (o abra un documento con contenido) para esta acción.");
        if (!SelectedWriting.NeedsText && Instruction.Trim().Length == 0) throw new InvalidOperationException("Escriba qué quiere que redacte.");
        var context = action == WritingAction.Draft ? Target?.GetDocumentText(3000) ?? "" : "";
        _lastAction = action;
        _lastSource = source;
        await Stream(AiTasks.Writing(action, source, Instruction, context), text => Output = text, ct);
        Output = AiTasks.CleanOutput(Output);
    });

    [RelayCommand]
    private Task AnotherVersion() => Run(async ct =>
    {
        if (_lastSource.Length == 0 && Instruction.Trim().Length == 0) throw new InvalidOperationException("Primero genere un texto.");
        var request = AiTasks.Writing(_lastAction, _lastSource, Instruction, "");
        var varied = request with { Temperature = Math.Min(1.0, request.Temperature + 0.3), Messages = request.Messages.Append(ChatMessage.User("Escribe una versión distinta a la anterior.")).ToList() };
        await Stream(varied, text => Output = text, ct);
        Output = AiTasks.CleanOutput(Output);
    });

    private async Task Stream(ChatRequest request, Action<string> update, CancellationToken ct)
    {
        var sb = new System.Text.StringBuilder();
        update("");
        await foreach (var chunk in _tasks.Service.StreamAsync(request, ct))
        {
            sb.Append(chunk);
            update(sb.ToString());
        }
    }

    [RelayCommand]
    private void InsertOutput() => Apply(() => Target!.InsertText(Output), Output, "Texto insertado. Ctrl+Z lo deshace.");

    [RelayCommand]
    private void ReplaceWithOutput() => Apply(() => Target!.ReplaceSelection(Output), Output, "Selección reemplazada. Ctrl+Z lo deshace.");

    [RelayCommand]
    private void CopyOutput()
    {
        if (Output.Length > 0) Clipboard.SetText(Output);
    }

    private void Apply(Action action, string text, string done)
    {
        ErrorMessage = "";
        if (Target is null || text.Trim().Length == 0) return;
        try
        {
            action();
            InfoMessage = done;
        }
        catch (Exception ex) when (ex is InvalidOperationException or NotSupportedException or ArgumentException)
        {
            ErrorMessage = ex.Message;
        }
    }

    // ───────────────────────────── Corregir ─────────────────────────────

    [ObservableProperty] private bool _reviewSelectionOnly;
    public ObservableCollection<CorrectionItem> Suggestions { get; } = new();

    [RelayCommand]
    private Task Review() => Run(async ct =>
    {
        Suggestions.Clear();
        if (Target is null) return;
        var selection = ReviewSelectionOnly || Target.HasTextSelection;
        ReviewSelectionOnly = selection;
        var text = selection ? Target.GetSelectedText() : Target.GetDocumentText(20000);
        if (text.Trim().Length == 0) throw new InvalidOperationException("No hay texto que revisar.");
        foreach (var c in await _tasks.ProofreadAsync(text, ct)) Suggestions.Add(new CorrectionItem(c));
        InfoMessage = Suggestions.Count == 0 ? "No se encontraron cambios que sugerir." : $"{Suggestions.Count} sugerencia(s). Desmarque las que no quiera y pulse Aplicar.";
    });

    [RelayCommand]
    private void ApplySuggestions()
    {
        var accepted = Suggestions.Where(s => s.Accepted).Select(s => s.Correction).ToList();
        if (Target is null || accepted.Count == 0) return;
        try
        {
            var count = Target.ApplyCorrections(accepted, ReviewSelectionOnly);
            foreach (var item in Suggestions.Where(s => s.Accepted).ToList()) Suggestions.Remove(item);
            InfoMessage = $"Se aplicaron {count} cambio(s). Ctrl+Z los deshace.";
        }
        catch (Exception ex) when (ex is InvalidOperationException or NotSupportedException)
        {
            ErrorMessage = ex.Message;
        }
    }

    [RelayCommand]
    private void RejectSuggestion(CorrectionItem? item)
    {
        if (item is not null) Suggestions.Remove(item);
    }

    [RelayCommand]
    private void SetAllSuggestions(string? value)
    {
        foreach (var s in Suggestions) s.Accepted = value == "true";
    }

    // ───────────────────────────── Traducir ─────────────────────────────

    [ObservableProperty] private string _targetLanguage;
    [ObservableProperty] private bool _translateSelectionOnly = true;
    [ObservableProperty] private double _progress;
    [ObservableProperty] private string _translatedText = "";
    [ObservableProperty] private string _pendingTranslationText = "";
    private IReadOnlyList<string>? _pendingTranslation;
    private bool _pendingSelectionOnly;

    partial void OnTargetLanguageChanged(string value)
    {
        var settings = _tasks.Service.Settings;
        settings.AiTranslateTo = value;
    }

    [RelayCommand]
    private Task Translate() => Run(async ct =>
    {
        if (Target is null) return;
        TranslatedText = "";
        _pendingTranslation = null;
        PendingTranslationText = "";
        Progress = 0;
        var selectionOnly = TranslateSelectionOnly;
        if (selectionOnly && Target.HasTextSelection && Target is not IPdfAssistantTarget)
        {
            // Selección: se muestra la traducción para insertarla o reemplazar con ella.
            await Stream(AiTasks.TranslateText(Target.GetSelectedText(), TargetLanguage), t => TranslatedText = t, ct);
            TranslatedText = AiTasks.CleanOutput(TranslatedText);
            return;
        }
        var segments = Target.GetTranslationSegments(selectionOnly);
        if (segments.Count == 0) throw new InvalidOperationException("No hay texto que traducir.");
        var translated = await _tasks.TranslateSegmentsAsync(segments, TargetLanguage, new Progress<double>(p => Progress = p), ct);
        _pendingTranslation = translated;
        _pendingSelectionOnly = selectionOnly;
        PendingTranslationText = $"Traducción lista: {segments.Count} fragmento(s) al {TargetLanguage.ToLowerInvariant()}. Pulse «Aplicar traducción» para sustituir el texto conservando el formato (Ctrl+Z lo deshace).";
    });

    [RelayCommand]
    private void ApplyTranslation()
    {
        if (Target is null || _pendingTranslation is null) return;
        try
        {
            Target.ApplyTranslation(_pendingTranslation, _pendingSelectionOnly);
            InfoMessage = "Traducción aplicada. Ctrl+Z la deshace.";
        }
        catch (Exception ex) when (ex is InvalidOperationException or NotSupportedException)
        {
            ErrorMessage = ex.Message;
        }
        _pendingTranslation = null;
        PendingTranslationText = "";
    }

    [RelayCommand]
    private void InsertTranslation() => Apply(() => Target!.InsertText(TranslatedText), TranslatedText, "Traducción insertada.");

    [RelayCommand]
    private void ReplaceWithTranslation() => Apply(() => Target!.ReplaceSelection(TranslatedText), TranslatedText, "Selección reemplazada por la traducción.");

    // ───────────────────────────── Preguntar (chat) ─────────────────────────────

    public ObservableCollection<ChatLine> Messages { get; } = new();
    [ObservableProperty] private string _chatInput = "";
    [ObservableProperty] private bool _useDocument = true;
    [ObservableProperty] private string _streamingAnswer = "";

    [RelayCommand]
    private Task SendChat() => Run(async ct =>
    {
        var question = ChatInput.Trim();
        if (question.Length == 0) return;
        ChatInput = "";
        Messages.Add(new ChatLine("user", question));
        var history = Messages.Select(m => new ChatMessage(m.Role, m.Text)).ToList();
        var context = UseDocument && Target is not null ? Target.GetDocumentText(12000) : "";
        try
        {
            await Stream(AiTasks.Chat(history, DocumentName, context), t => StreamingAnswer = t, ct);
            Messages.Add(new ChatLine("assistant", AiTasks.CleanOutput(StreamingAnswer)));
        }
        finally
        {
            StreamingAnswer = "";
        }
    });

    [RelayCommand]
    private void ClearChat() => Messages.Clear();

    [RelayCommand]
    private void InsertAnswer(ChatLine? line)
    {
        line ??= Messages.LastOrDefault(m => !m.IsUser);
        if (line is not null) Apply(() => Target!.InsertText(line.Text), line.Text, "Respuesta insertada.");
    }

    // ───────────────────────────── NovaCalc ─────────────────────────────

    [ObservableProperty] private string _formulaRequest = "";
    [ObservableProperty] private string _formulaResult = "";
    [ObservableProperty] private string _analysis = "";

    [RelayCommand]
    private Task GenerateFormula() => Run(async ct =>
    {
        if (Target is not IFormulaAssistantTarget calc) return;
        if (FormulaRequest.Trim().Length == 0) throw new InvalidOperationException("Describa el cálculo, por ejemplo: «suma las ventas de noviembre».");
        var response = await _tasks.Service.CompleteAsync(AiTasks.Formula(FormulaRequest, calc.DescribeSheet(25), calc.ActiveCellAddress), ct);
        FormulaResult = AiTasks.ExtractFormula(response) ?? throw new InvalidOperationException("El modelo no devolvió una fórmula. Pruebe a describir el cálculo de otra forma.");
    });

    [RelayCommand]
    private void InsertFormula()
    {
        if (Target is IFormulaAssistantTarget calc && FormulaResult.Length > 0)
            Apply(() => calc.SetActiveCellFormula(FormulaResult), FormulaResult, $"Fórmula escrita en {calc.ActiveCellAddress}. Ctrl+Z la deshace.");
    }

    [RelayCommand]
    private Task ExplainFormula() => Run(async ct =>
    {
        if (Target is not IFormulaAssistantTarget calc) return;
        var formula = calc.ActiveCellFormula ?? throw new InvalidOperationException("La celda activa no tiene fórmula. Seleccione una celda con fórmula.");
        await Stream(AiTasks.ExplainFormula(formula, calc.ActiveCellAddress), t => Analysis = t, ct);
        Analysis = AiTasks.CleanOutput(Analysis);
    });

    [RelayCommand]
    private Task AnalyzeData() => Run(async ct =>
    {
        if (Target is not IFormulaAssistantTarget calc) return;
        var table = calc.SelectionAsTable(200);
        if (table.Trim().Length == 0) throw new InvalidOperationException("Seleccione los datos que quiere analizar.");
        await Stream(AiTasks.AnalyzeData(table, FormulaRequest), t => Analysis = t, ct);
        Analysis = AiTasks.CleanOutput(Analysis);
    });

    [RelayCommand]
    private void InsertAnalysis() => Apply(() => Target!.InsertText(Analysis), Analysis, "Análisis insertado desde la celda activa.");

    // ───────────────────────────── NovaSlides ─────────────────────────────

    [ObservableProperty] private string _topic = "";
    [ObservableProperty] private int _slideCount = 6;
    [ObservableProperty] private SourceDocument? _selectedSource = TopicOnly;
    [ObservableProperty] private string _notesDraft = "";
    public ObservableCollection<OutlineSlide> Outline { get; } = new();
    public IReadOnlyList<int> SlideCounts { get; } = new[] { 3, 4, 5, 6, 8, 10, 12 };
    private static readonly SourceDocument TopicOnly = new("Sólo el tema", _ => "");
    private IReadOnlyList<SourceDocument>? _sources;
    public IReadOnlyList<SourceDocument> Sources => _sources ??= new[] { TopicOnly }.Concat(_openDocuments()).ToList();

    [RelayCommand]
    private void RefreshSources()
    {
        var selected = SelectedSource?.Name;
        _sources = null;
        OnPropertyChanged(nameof(Sources));
        SelectedSource = Sources.FirstOrDefault(s => s.Name == selected) ?? TopicOnly;
    }

    [RelayCommand]
    private Task GenerateOutline() => Run(async ct =>
    {
        Outline.Clear();
        var source = SelectedSource?.Text(8000) ?? "";
        if (Topic.Trim().Length == 0 && source.Trim().Length == 0) throw new InvalidOperationException("Escriba el tema de la presentación o elija un documento de partida.");
        var response = await _tasks.Service.CompleteAsync(AiTasks.PresentationOutline(Topic.Trim().Length > 0 ? Topic : "el contenido del documento", SlideCount, source), ct);
        foreach (var slide in AiTasks.ParseOutline(response)) Outline.Add(slide);
        if (Outline.Count == 0) throw new InvalidOperationException("El modelo no devolvió diapositivas. Pruebe de nuevo o use otro modelo.");
        InfoMessage = $"{Outline.Count} diapositiva(s) propuestas. Revise y pulse «Crear diapositivas».";
    });

    [RelayCommand]
    private void CreateSlides()
    {
        if (Target is IPresentationAssistantTarget slides && Outline.Count > 0)
            Apply(() => slides.AddSlides(Outline.ToList()), "x", $"Se crearon {Outline.Count} diapositivas. Ctrl+Z las deshace.");
    }

    [RelayCommand]
    private Task GenerateNotes() => Run(async ct =>
    {
        if (Target is not IPresentationAssistantTarget slides) return;
        var text = slides.CurrentSlideText;
        if (text.Trim().Length == 0) throw new InvalidOperationException("La diapositiva actual no tiene texto.");
        await Stream(AiTasks.SpeakerNotes(text), t => NotesDraft = t, ct);
        NotesDraft = AiTasks.CleanOutput(NotesDraft);
    });

    [RelayCommand]
    private void UseNotes()
    {
        if (Target is IPresentationAssistantTarget slides && NotesDraft.Trim().Length > 0)
            Apply(() => slides.SetCurrentSlideNotes(NotesDraft), NotesDraft, "Notas del orador actualizadas. Ctrl+Z lo deshace.");
    }
}
