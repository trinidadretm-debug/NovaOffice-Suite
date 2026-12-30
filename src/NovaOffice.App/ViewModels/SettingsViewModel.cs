using System.Collections.ObjectModel;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using NovaOffice.App.Services;
using NovaOffice.Core;
using NovaOffice.Core.Data;
using NovaOffice.Core.Localization;
using NovaOffice.Proofing;
using NovaOffice.AI;

namespace NovaOffice.App.ViewModels;

public sealed record Option<T>(T Value, string Label);

public sealed record ReplacementItem(string Wrong, string Correct);

/// <summary>Configuración general y de protección de datos.</summary>
public sealed partial class SettingsViewModel : ObservableObject
{
    private readonly CoreServices _core;
    private readonly DialogService _dialogs;
    private readonly ThemeService _theme;
    private readonly AiService _ai;

    public SettingsViewModel(CoreServices core, DialogService dialogs, ThemeService theme, AiService ai)
    {
        _core = core;
        _dialogs = dialogs;
        _theme = theme;
        _ai = ai;
        Reload();
    }

    public IReadOnlyList<Option<string>> Languages { get; private set; } = Array.Empty<Option<string>>();
    public IReadOnlyList<Option<AppTheme>> Themes { get; private set; } = Array.Empty<Option<AppTheme>>();
    public IReadOnlyList<int> IntervalPresets { get; } = new[] { 10, 15, 30, 60, 120, 300 };

    public string RecoveryFolder => _core.Paths.Recovery;
    public string VersionsFolder => _core.Paths.Versions;
    public string DataFolder => _core.Paths.Root;

    [ObservableProperty] private string _language = "es";
    [ObservableProperty] private AppTheme _selectedTheme;
    [ObservableProperty] private string _defaultFolder = "";
    [ObservableProperty] private int _autoSaveIntervalSeconds;
    [ObservableProperty] private int _recoverySnapshots;
    [ObservableProperty] private int _maxVersions;
    [ObservableProperty] private string _statusMessage = "";

    // Revisión
    public IReadOnlyList<Option<string>> SpellLanguages { get; } =
        ProofingLanguage.All.Select(l => new Option<string>(l.Code, l.DisplayName)).ToList();
    public ObservableCollection<string> PersonalWords { get; } = new();
    public ObservableCollection<ReplacementItem> Replacements { get; } = new();
    [ObservableProperty] private string _spellLanguage = "es-DO";
    [ObservableProperty] private bool _spellCheckEnabled;
    [ObservableProperty] private bool _grammarEnabled;
    [ObservableProperty] private bool _autoCorrectEnabled;
    [ObservableProperty] private bool _capitalizeSentences;
    [ObservableProperty] private bool _fixDoubleSpaces;
    [ObservableProperty] private bool _fixAccents;
    [ObservableProperty] private bool _fixTwoInitialCaps;
    [ObservableProperty] private bool _useReplacementList;
    [ObservableProperty] private string _userName = "";
    [ObservableProperty] private string _newWord = "";
    [ObservableProperty] private string _newWrong = "";
    [ObservableProperty] private string _newCorrect = "";

    // Asistente de IA
    public IReadOnlyList<string> AiProviders { get; } = AiProviderPreset.All.Select(p => p.Name).ToList();
    public ObservableCollection<string> AiModels { get; } = new();
    [ObservableProperty] private string _aiProvider = "Ollama";
    [ObservableProperty] private string _aiEndpoint = "";
    [ObservableProperty] private string _aiModel = "";
    [ObservableProperty] private bool _aiBackgroundGrammar;
    [ObservableProperty] private string _aiStatus = "";
    [ObservableProperty] private bool _aiChecking;
    /// <summary>Clave escrita por el usuario (sólo en memoria; se guarda cifrada). Vacía = conservar la actual.</summary>
    public string AiApiKeyInput { get; set; } = "";
    public bool AiHasStoredKey => _core.Settings.Current.AiApiKeys.GetValueOrDefault(AiProvider, "").Length > 0;
    /// <summary>La clave escrita ya no vale (se guardó o se cambió de proveedor): la vista vacía su cuadro.</summary>
    public event EventHandler? AiKeyInputCleared;

    private void ClearAiKeyInput()
    {
        AiApiKeyInput = "";
        AiKeyInputCleared?.Invoke(this, EventArgs.Empty);
        OnPropertyChanged(nameof(AiHasStoredKey));
    }

    public AiProviderPreset AiPreset => AiProviderPreset.Find(AiProvider);
    public string AiProviderHint => AiPreset.Hint;
    public bool AiNeedsKey => AiPreset.NeedsKey || AiProvider == "Otro compatible";
    public bool AiIsCloud => !AiProviderPreset.StaysOnThisPc(AiProvider, AiEndpoint, AiModel);

    partial void OnAiEndpointChanged(string value) => OnPropertyChanged(nameof(AiIsCloud));
    partial void OnAiModelChanged(string value) => OnPropertyChanged(nameof(AiIsCloud));

    // General
    [ObservableProperty] private bool _reopenDocuments;
    [ObservableProperty] private bool _checkForUpdates;

    partial void OnAiProviderChanged(string value)
    {
        var preset = AiProviderPreset.Find(value);
        if (!_loading) AiEndpoint = preset.Endpoint;
        ClearAiKeyInput();
        OnPropertyChanged(nameof(AiProviderHint));
        OnPropertyChanged(nameof(AiNeedsKey));
        OnPropertyChanged(nameof(AiIsCloud));
        if (!_loading) foreach (var old in AiModels.Where(m => m != AiModel).ToList()) AiModels.Remove(old);
    }

    private bool _loading;

    private AppSettings AiCandidate()
    {
        var s = _core.Settings.Current.Clone();
        s.UseAiProvider(AiProvider, AiApiKeyInput.Trim().Length > 0 ? SecretProtector.Protect(AiApiKeyInput.Trim()) : null);
        s.AiEndpoint = AiEndpoint.Trim();
        s.AiModel = AiModel.Trim();
        return s;
    }

    /// <summary>Comprueba la conexión con los datos escritos (sin guardarlos) y rellena la lista de modelos.</summary>
    [RelayCommand]
    private async Task CheckAi()
    {
        AiChecking = true;
        AiStatus = "Comprobando…";
        try
        {
            var candidate = AiCandidate();
            var status = await _ai.CheckAsync(candidate);
            // Se actualiza la lista sin vaciarla: vaciar un ComboBox editable borra el texto y con él el modelo elegido.
            var current = AiModel;
            foreach (var old in AiModels.Where(m => m != current && !status.Models.Contains(m)).ToList()) AiModels.Remove(old);
            foreach (var m in status.Models.Where(m => !AiModels.Contains(m))) AiModels.Add(m);
            AiModel = current;
            if (AiModel.Length == 0 && AiModels.Count > 0) AiModel = AiModels[0];
            AiStatus = status.Models.Count > 0
                ? $"Conectado: {status.Models.Count} modelo(s) disponible(s)." + (AiModel.Length > 0 ? " Pulse Guardar para usar «" + AiModel + "»." : "")
                : status.Message;
        }
        finally
        {
            AiChecking = false;
        }
    }

    public void Reload()
    {
        var L = Localizer.Instance;
        Languages = L.GetAvailableLanguages().Select(l => new Option<string>(l.Code, l.Name)).ToList();
        Themes = new[]
        {
            new Option<AppTheme>(AppTheme.System, L["Settings_ThemeSystem"]),
            new Option<AppTheme>(AppTheme.Light, L["Settings_ThemeLight"]),
            new Option<AppTheme>(AppTheme.Dark, L["Settings_ThemeDark"]),
        };
        OnPropertyChanged(nameof(Languages));
        OnPropertyChanged(nameof(Themes));

        var s = _core.Settings.Current;
        Language = s.UiLanguage;
        SelectedTheme = s.Theme;
        DefaultFolder = s.DefaultFolder;
        AutoSaveIntervalSeconds = s.AutoSaveIntervalSeconds;
        RecoverySnapshots = s.RecoverySnapshotsPerDocument;
        MaxVersions = s.MaxVersionsPerDocument;
        SpellLanguage = s.SpellCheckLanguage;
        SpellCheckEnabled = s.SpellCheckEnabled;
        GrammarEnabled = s.BackgroundGrammarEnabled;
        AutoCorrectEnabled = s.AutoCorrectEnabled;
        CapitalizeSentences = s.AutoCapitalizeSentences;
        FixDoubleSpaces = s.AutoFixDoubleSpaces;
        FixAccents = s.AutoFixAccents;
        FixTwoInitialCaps = s.AutoFixTwoInitialCaps;
        UseReplacementList = s.UseReplacementList;
        UserName = s.UserName;
        _loading = true;
        AiProvider = s.AiProvider;
        AiEndpoint = string.IsNullOrWhiteSpace(s.AiEndpoint) ? AiProviderPreset.Find(s.AiProvider).Endpoint : s.AiEndpoint;
        AiModel = s.AiModel;
        AiBackgroundGrammar = s.AiBackgroundGrammar;
        _loading = false;
        if (AiModel.Length > 0 && !AiModels.Contains(AiModel)) AiModels.Add(AiModel);
        ClearAiKeyInput();
        ReopenDocuments = s.ReopenDocumentsOnStart;
        CheckForUpdates = s.CheckForUpdates;
        ReloadLists();
        StatusMessage = "";
    }

    private void ReloadLists()
    {
        OnSpellLanguageChanged(SpellLanguage);
        Replacements.Clear();
        foreach (var entry in _core.Dictionary.GetAutoCorrectEntries().OrderBy(e => e.Key, StringComparer.CurrentCultureIgnoreCase))
            Replacements.Add(new ReplacementItem(entry.Key, entry.Value));
    }

    partial void OnSpellLanguageChanged(string value)
    {
        PersonalWords.Clear();
        foreach (var w in _core.Dictionary.GetPersonalWords(value)) PersonalWords.Add(w);
    }

    [RelayCommand]
    private void AddWord()
    {
        if (string.IsNullOrWhiteSpace(NewWord)) return;
        _core.Dictionary.AddPersonalWord(NewWord.Trim(), SpellLanguage);
        NewWord = "";
        OnSpellLanguageChanged(SpellLanguage);
    }

    [RelayCommand]
    private void RemoveWord(string word)
    {
        _core.Dictionary.RemovePersonalWord(word, SpellLanguage);
        PersonalWords.Remove(word);
    }

    [RelayCommand]
    private void AddReplacement()
    {
        if (string.IsNullOrWhiteSpace(NewWrong) || string.IsNullOrWhiteSpace(NewCorrect)) return;
        _core.Dictionary.SetAutoCorrectEntry(NewWrong.Trim(), NewCorrect.Trim());
        NewWrong = "";
        NewCorrect = "";
        ReloadLists();
    }

    [RelayCommand]
    private void RemoveReplacement(ReplacementItem item)
    {
        _core.Dictionary.RemoveAutoCorrectEntry(item.Wrong);
        Replacements.Remove(item);
    }

    [RelayCommand]
    private void BrowseFolder()
    {
        var folder = _dialogs.PickFolder(DefaultFolder);
        if (folder is not null) DefaultFolder = folder;
    }

    [RelayCommand]
    private void Save()
    {
        var s = _core.Settings.Current.Clone();
        s.UiLanguage = Language;
        s.Theme = SelectedTheme;
        s.DefaultFolder = DefaultFolder;
        s.AutoSaveIntervalSeconds = AutoSaveIntervalSeconds;
        s.RecoverySnapshotsPerDocument = RecoverySnapshots;
        s.MaxVersionsPerDocument = MaxVersions;
        s.SpellCheckLanguage = SpellLanguage;
        s.SpellCheckEnabled = SpellCheckEnabled;
        s.BackgroundGrammarEnabled = GrammarEnabled;
        s.AutoCorrectEnabled = AutoCorrectEnabled;
        s.AutoCapitalizeSentences = CapitalizeSentences;
        s.AutoFixDoubleSpaces = FixDoubleSpaces;
        s.AutoFixAccents = FixAccents;
        s.AutoFixTwoInitialCaps = FixTwoInitialCaps;
        s.UseReplacementList = UseReplacementList;
        s.UserName = UserName;
        var ai = AiCandidate();
        s.AiProvider = ai.AiProvider;
        s.AiEndpoint = ai.AiEndpoint;
        s.AiModel = ai.AiModel;
        s.AiApiKeys = ai.AiApiKeys;
        s.AiApiKey = ai.AiApiKey;
        s.ReopenDocumentsOnStart = ReopenDocuments;
        if (!ReopenDocuments) s.LastSession = new List<string>();
        s.CheckForUpdates = CheckForUpdates;
        s.AiBackgroundGrammar = AiBackgroundGrammar;
        _core.Settings.Save(s);

        _theme.Apply(s.Theme);
        if (Localizer.Instance.CurrentLanguage != s.UiLanguage) Localizer.Instance.SetLanguage(s.UiLanguage);

        Reload(); // muestra los valores ya normalizados (por ejemplo, intervalo mínimo de 5 s)
        StatusMessage = Localizer.Instance["Settings_Saved"];
    }

    [RelayCommand]
    private void ResetDefaults()
    {
        var d = new AppSettings();
        Language = d.UiLanguage;
        SelectedTheme = d.Theme;
        DefaultFolder = d.DefaultFolder;
        AutoSaveIntervalSeconds = d.AutoSaveIntervalSeconds;
        RecoverySnapshots = d.RecoverySnapshotsPerDocument;
        MaxVersions = d.MaxVersionsPerDocument;
        SpellLanguage = d.SpellCheckLanguage;
        SpellCheckEnabled = d.SpellCheckEnabled;
        GrammarEnabled = d.BackgroundGrammarEnabled;
        AutoCorrectEnabled = d.AutoCorrectEnabled;
        CapitalizeSentences = d.AutoCapitalizeSentences;
        FixDoubleSpaces = d.AutoFixDoubleSpaces;
        FixAccents = d.AutoFixAccents;
        FixTwoInitialCaps = d.AutoFixTwoInitialCaps;
        UseReplacementList = d.UseReplacementList;
        ReopenDocuments = d.ReopenDocumentsOnStart;
        CheckForUpdates = d.CheckForUpdates;
        AiProvider = d.AiProvider;
        AiEndpoint = d.AiEndpoint;
        AiModel = d.AiModel;
        AiBackgroundGrammar = d.AiBackgroundGrammar;
        StatusMessage = Localizer.Instance["Settings_ResetHint"];
    }

    [RelayCommand]
    private void OpenFolder(string path) => _dialogs.RevealInExplorer(path);
}

