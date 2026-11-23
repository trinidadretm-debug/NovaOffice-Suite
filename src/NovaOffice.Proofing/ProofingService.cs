using System.Collections.Concurrent;
using NovaOffice.Core.Data;
using NovaOffice.Core.Storage;

namespace NovaOffice.Proofing;

/// <summary>
/// Servicio de revisión compartido por todos los módulos (NovaWriter, NovaSlides, celdas de
/// NovaCalc y edición de texto en NovaPDF). Une ortografía, gramática y autocorrección y
/// se mantiene sincronizado con la configuración y el diccionario personal.
/// </summary>
public sealed class ProofingService
{
    private readonly string _dictionariesFolder;
    private readonly DictionaryStore _store;
    private readonly IGrammarChecker _grammar;
    private readonly ConcurrentDictionary<string, IReadOnlyList<ProofingIssue>> _paragraphCache = new(StringComparer.Ordinal);
    private Task<SpellChecker?> _spell;
    private IReadOnlyDictionary<string, string> _replacements;

    public ProofingService(string dictionariesFolder, DictionaryStore store, AppSettings settings,
        IGrammarChecker? grammar = null)
    {
        _dictionariesFolder = dictionariesFolder;
        _store = store;
        _grammar = grammar ?? new LocalGrammarChecker();
        store.SeedAutoCorrect(BuiltInAutoCorrect.Entries, BuiltInAutoCorrect.Version);
        _replacements = store.GetAutoCorrectEntries();
        AutoCorrectOptions = new AutoCorrectOptions();
        AutoCorrect = new AutoCorrectEngine(IsWordCorrect, w => Spell?.Suggest(w, 6) ?? Array.Empty<string>(),
            () => _replacements, AutoCorrectOptions);
        Language = ProofingLanguage.Find(settings.SpellCheckLanguage);
        ApplySettings(settings);
        _spell = LoadSpellAsync(Language);
        store.Changed += (_, _) => ReloadUserData();
    }

    public ProofingLanguage Language { get; private set; }
    public bool SpellCheckEnabled { get; set; } = true;
    public bool GrammarEnabled { get; set; } = true;
    public AutoCorrectOptions AutoCorrectOptions { get; }
    public AutoCorrectEngine AutoCorrect { get; }

    /// <summary>Corrector cargado, o null mientras se carga el diccionario (en segundo plano).</summary>
    public SpellChecker? Spell => _spell.IsCompletedSuccessfully ? _spell.Result : null;

    public Task WhenReady => _spell;

    /// <summary>Se dispara cuando cambian las reglas (idioma, diccionario, opciones): hay que revisar de nuevo.</summary>
    public event EventHandler? RulesChanged;

    public void ApplySettings(AppSettings s)
    {
        SpellCheckEnabled = s.SpellCheckEnabled;
        GrammarEnabled = s.BackgroundGrammarEnabled;
        AutoCorrectOptions.Enabled = s.AutoCorrectEnabled;
        AutoCorrectOptions.CapitalizeSentences = s.AutoCapitalizeSentences;
        AutoCorrectOptions.FixDoubleSpaces = s.AutoFixDoubleSpaces;
        AutoCorrectOptions.FixAccents = s.AutoFixAccents;
        AutoCorrectOptions.FixTwoInitialCaps = s.AutoFixTwoInitialCaps;
        AutoCorrectOptions.UseReplacementList = s.UseReplacementList;

        var language = ProofingLanguage.Find(s.SpellCheckLanguage);
        if (language != Language)
        {
            Language = language;
            _spell = LoadSpellAsync(language);
        }
        InvalidateCache();
    }

    private async Task<SpellChecker?> LoadSpellAsync(ProofingLanguage language)
    {
        try
        {
            var checker = await SpellChecker.LoadAsync(_dictionariesFolder, language).ConfigureAwait(false);
            checker.SetPersonalWords(_store.GetPersonalWords(language.Code));
            InvalidateCache();
            return checker;
        }
        catch (Exception ex) when (ex is IOException or InvalidDataException or UnauthorizedAccessException)
        {
            AppLog.Error($"No se pudo cargar el diccionario {language.Code}", ex);
            return null;
        }
    }

    public bool IsWordCorrect(string word) => Spell?.IsCorrect(word) ?? true;

    public IReadOnlyList<string> Suggest(string word) => Spell?.Suggest(word) ?? Array.Empty<string>();

    /// <summary>Revisa un párrafo completo (ortografía + gramática). El resultado se guarda en caché.</summary>
    public IReadOnlyList<ProofingIssue> CheckParagraph(string text)
    {
        if (string.IsNullOrWhiteSpace(text) || (!SpellCheckEnabled && !GrammarEnabled)) return Array.Empty<ProofingIssue>();
        return _paragraphCache.GetOrAdd(text, CheckCore);
    }

    private IReadOnlyList<ProofingIssue> CheckCore(string text)
    {
        var issues = new List<ProofingIssue>();
        var spell = Spell;
        if (SpellCheckEnabled && spell is not null)
        {
            foreach (var token in TextTokenizer.Words(text))
            {
                if (spell.IsCorrect(token.Text)) continue;
                issues.Add(new ProofingIssue(token.Start, token.Length, ProofingIssueKind.Spelling, token.Text,
                    "Posible error ortográfico.", Array.Empty<string>()));
            }
        }

        if (GrammarEnabled)
        {
            foreach (var issue in _grammar.Check(text, Language))
                if (!issues.Any(i => i.Start < issue.End && issue.Start < i.End))
                    issues.Add(issue);
            // Revisor adicional (la IA en segundo plano): devuelve lo que ya tenga y avisa cuando llegue más.
            if (ExtraGrammar is { } extra)
                foreach (var issue in extra.Check(text, Language))
                    if (!issues.Any(i => i.Start < issue.End && issue.Start < i.End))
                        issues.Add(issue);
        }

        if (_paragraphCache.Count > 20_000) _paragraphCache.Clear();
        return issues.OrderBy(i => i.Start).ToList();
    }

    public void IgnoreAll(string word)
    {
        Spell?.Ignore(word);
        InvalidateCache();
    }

    public void AddToDictionary(string word)
    {
        _store.AddPersonalWord(word, Language.Code); // dispara ReloadUserData
    }

    public void AddAutoCorrect(string wrong, string correct) => _store.SetAutoCorrectEntry(wrong, correct);

    private void ReloadUserData()
    {
        _replacements = _store.GetAutoCorrectEntries();
        Spell?.SetPersonalWords(_store.GetPersonalWords(Language.Code));
        InvalidateCache();
    }

    /// <summary>Revisor gramatical adicional (la IA). Se consulta después del local y no debe bloquear.</summary>
    public IGrammarChecker? ExtraGrammar { get; set; }

    /// <summary>Llegaron resultados nuevos para estos párrafos: se vuelven a revisar y se repintan los subrayados.</summary>
    public void RefreshParagraphs(IEnumerable<string> paragraphs)
    {
        foreach (var p in paragraphs) _paragraphCache.TryRemove(p, out _);
        RulesChanged?.Invoke(this, EventArgs.Empty);
    }

    private void InvalidateCache()
    {
        _paragraphCache.Clear();
        RulesChanged?.Invoke(this, EventArgs.Empty);
    }
}
