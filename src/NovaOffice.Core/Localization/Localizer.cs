using System.ComponentModel;
using System.Text.Json;

namespace NovaOffice.Core.Localization;

/// <summary>
/// Traducciones de la interfaz cargadas desde Languages\{código}.json junto al ejecutable.
/// Para añadir un idioma basta con copiar es.json, traducir los valores y reiniciar.
/// El español es el idioma base: cualquier clave que falte en otro idioma se muestra en español.
/// </summary>
public sealed class Localizer : INotifyPropertyChanged
{
    public const string BaseLanguage = "es";
    private Dictionary<string, string> _base = new();
    private Dictionary<string, string> _current = new();
    private string _languagesFolder = Path.Combine(AppContext.BaseDirectory, "Languages");

    public static Localizer Instance { get; } = new();

    public event PropertyChangedEventHandler? PropertyChanged;

    public string CurrentLanguage { get; private set; } = BaseLanguage;

    public string this[string key] =>
        _current.TryGetValue(key, out var value) || _base.TryGetValue(key, out value) ? value : key;

    public string Format(string key, params object?[] args) => string.Format(this[key], args);

    public void Initialize(string languagesFolder, string language)
    {
        _languagesFolder = languagesFolder;
        _base = LoadFile(BaseLanguage);
        SetLanguage(language);
    }

    public void SetLanguage(string language)
    {
        _current = language == BaseLanguage ? _base : LoadFile(language);
        CurrentLanguage = _current.Count > 0 ? language : BaseLanguage;
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs("Item[]"));
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(CurrentLanguage)));
    }

    /// <summary>Idiomas disponibles: (código, nombre nativo leído de la clave "_LanguageName").</summary>
    public IReadOnlyList<(string Code, string Name)> GetAvailableLanguages()
    {
        if (!Directory.Exists(_languagesFolder)) return new[] { (BaseLanguage, "Español") };
        return Directory.EnumerateFiles(_languagesFolder, "*.json")
            .Select(f => Path.GetFileNameWithoutExtension(f))
            .Select(code => (code, LoadFile(code).GetValueOrDefault("_LanguageName", code)))
            .OrderBy(x => x.code == BaseLanguage ? 0 : 1).ThenBy(x => x.Item2)
            .ToList();
    }

    private Dictionary<string, string> LoadFile(string language)
    {
        var path = Path.Combine(_languagesFolder, language + ".json");
        try
        {
            if (!File.Exists(path)) return new();
            return JsonSerializer.Deserialize<Dictionary<string, string>>(File.ReadAllText(path)) ?? new();
        }
        catch (JsonException ex)
        {
            Storage.AppLog.Warn($"Archivo de idioma inválido: {path}", ex);
            return new();
        }
    }
}
