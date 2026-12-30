using System.Reflection;
using System.Text.Json;
using NovaOffice.Core.Storage;

namespace NovaOffice.Core.Data;

public enum AppTheme { System, Light, Dark }

/// <summary>Configuración de la suite. Cada propiedad se guarda como una fila en la tabla Settings.</summary>
public sealed class AppSettings
{
    // General
    public string UiLanguage { get; set; } = "es";
    public AppTheme Theme { get; set; } = AppTheme.System;
    public string DefaultFolder { get; set; } =
        Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
    public bool ReopenDocumentsOnStart { get; set; } = false;
    /// <summary>Archivos abiertos al cerrar la suite, en orden (para volver a abrirlos).</summary>
    public List<string> LastSession { get; set; } = new();

    // Protección de datos
    public int AutoSaveIntervalSeconds { get; set; } = 30;
    public int RecoverySnapshotsPerDocument { get; set; } = 10;
    public int MaxVersionsPerDocument { get; set; } = 20;

    // Revisión (usado por NovaWriter y demás módulos de texto)
    public bool SpellCheckEnabled { get; set; } = true;
    public bool AutoCorrectEnabled { get; set; } = true;
    public bool BackgroundGrammarEnabled { get; set; } = true;
    public string SpellCheckLanguage { get; set; } = "es-DO";
    public bool AutoCapitalizeSentences { get; set; } = true;
    public bool AutoFixDoubleSpaces { get; set; } = true;
    public bool AutoFixAccents { get; set; } = true;
    public bool AutoFixTwoInitialCaps { get; set; } = true;
    public bool UseReplacementList { get; set; } = true;

    /// <summary>Nombre que aparece en comentarios y control de cambios.</summary>
    public string UserName { get; set; } = Environment.UserName;

    /// <summary>Autoridad de sello de tiempo (RFC 3161) para las firmas digitales de PDF. Vacía = sin sello.</summary>
    public string TimestampServer { get; set; } = "";

    /// <summary>Consultar en GitHub, al arrancar, si hay una versión más reciente (sin enviar datos del usuario).</summary>
    public bool CheckForUpdates { get; set; }

    // Asistente de IA (proveedor local por defecto)
    public string AiProvider { get; set; } = "Ollama";
    public string AiEndpoint { get; set; } = "http://localhost:11434/v1";
    public string AiModel { get; set; } = "";
    /// <summary>Clave del proveedor en la nube, cifrada con DPAPI del usuario ("dpapi:…"). Vacía para los locales.</summary>
    public string AiApiKey { get; set; } = "";
    /// <summary>Una clave cifrada por proveedor: la de uno nunca se envía a otro.</summary>
    public Dictionary<string, string> AiApiKeys { get; set; } = new();
    /// <summary>Revisión gramatical con la IA mientras se escribe (sólo si hay un modelo disponible).</summary>
    public bool AiBackgroundGrammar { get; set; } = true;
    /// <summary>Idioma de destino preferido para traducir.</summary>
    public string AiTranslateTo { get; set; } = "Inglés";

    public AppSettings Clone()
    {
        var copy = (AppSettings)MemberwiseClone();
        copy.LastSession = new List<string>(LastSession);
        copy.AiApiKeys = new Dictionary<string, string>(AiApiKeys);
        return copy;
    }

    /// <summary>Cambia de proveedor de IA y deja activa su propia clave (vacía si no tiene).</summary>
    public void UseAiProvider(string provider, string? newProtectedKey = null)
    {
        AiProvider = provider;
        if (newProtectedKey is not null) AiApiKeys[provider] = newProtectedKey;
        AiApiKey = AiApiKeys.GetValueOrDefault(provider, "");
    }

    /// <summary>Corrige valores fuera de rango (por ejemplo editados a mano).</summary>
    public void Normalize()
    {
        LastSession ??= new List<string>();
        AiApiKeys ??= new Dictionary<string, string>();
        // Hasta la 0.6 había una sola clave: era la del proveedor elegido.
        if (AiApiKey.Length > 0 && !AiApiKeys.ContainsKey(AiProvider)) AiApiKeys[AiProvider] = AiApiKey;
        AutoSaveIntervalSeconds = Math.Clamp(AutoSaveIntervalSeconds, 5, 1800);
        RecoverySnapshotsPerDocument = Math.Clamp(RecoverySnapshotsPerDocument, 1, 50);
        MaxVersionsPerDocument = Math.Clamp(MaxVersionsPerDocument, 1, 100);
        if (string.IsNullOrWhiteSpace(DefaultFolder) || !Directory.Exists(DefaultFolder))
            DefaultFolder = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
        if (string.IsNullOrWhiteSpace(UiLanguage)) UiLanguage = "es";
        if (string.IsNullOrWhiteSpace(SpellCheckLanguage)) SpellCheckLanguage = "es-DO";
        if (string.IsNullOrWhiteSpace(UserName)) UserName = Environment.UserName;
    }
}

public sealed class SettingsService
{
    private static readonly PropertyInfo[] Properties = typeof(AppSettings)
        .GetProperties(BindingFlags.Public | BindingFlags.Instance)
        .Where(p => p.CanRead && p.CanWrite).ToArray();

    private readonly NovaDatabase _db;

    public SettingsService(NovaDatabase db)
    {
        _db = db;
        Current = Load();
    }

    public AppSettings Current { get; private set; }

    public event EventHandler<AppSettings>? SettingsChanged;

    public AppSettings Load()
    {
        var settings = new AppSettings();
        var stored = _db.Query("SELECT Key, Value FROM Settings", r => (r.GetString(0), r.GetString(1)))
            .ToDictionary(x => x.Item1, x => x.Item2);

        foreach (var property in Properties)
        {
            if (!stored.TryGetValue(property.Name, out var json)) continue;
            try
            {
                property.SetValue(settings, JsonSerializer.Deserialize(json, property.PropertyType));
            }
            catch (JsonException ex)
            {
                AppLog.Warn($"Valor de configuración inválido para {property.Name}; se usa el predeterminado.", ex);
            }
        }

        settings.Normalize();
        return settings;
    }

    public void Save(AppSettings settings)
    {
        settings.Normalize();
        using var connection = _db.Open();
        using var tx = connection.BeginTransaction();
        foreach (var property in Properties)
        {
            using var cmd = NovaDatabase.Create(connection,
                "INSERT INTO Settings(Key, Value) VALUES($k, $v) ON CONFLICT(Key) DO UPDATE SET Value = excluded.Value",
                ("$k", property.Name),
                ("$v", JsonSerializer.Serialize(property.GetValue(settings), property.PropertyType)));
            cmd.Transaction = tx;
            cmd.ExecuteNonQuery();
        }
        tx.Commit();

        Current = settings.Clone();
        SettingsChanged?.Invoke(this, Current);
    }
}
