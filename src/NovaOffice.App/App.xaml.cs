using System.Windows;
using System.Windows.Threading;
using NovaOffice.App.Services;
using NovaOffice.App.ViewModels;
using NovaOffice.App.Views;
using NovaOffice.Core;
using NovaOffice.Core.Localization;
using NovaOffice.Core.Platform;
using NovaOffice.Core.Storage;
using NovaOffice.Proofing;
using NovaOffice.Writer;
using NovaOffice.Calc;
using NovaOffice.Slides;
using NovaOffice.Pdf;
using NovaOffice.AI;
using NovaOffice.Core.Modules;

namespace NovaOffice.App;

public partial class App : Application
{
    private SingleInstance? _singleInstance;
    private CoreServices? _core;
    private MainViewModel? _main;
    private AiService? _ai;
    private AiGrammarChecker? _aiGrammar;

    public ThemeService Theme { get; } = new();

    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);
        AccessibleNames.Enable();

        // 1) Una sola instancia: si ya hay una abierta, se le pasan los archivos y salimos.
        // Con otra carpeta de datos (NOVAOFFICE_DATA_DIR, pruebas) no se comparte recuperación: es otra instancia.
        var appId = "NovaOffice.Suite";
        if (Environment.GetEnvironmentVariable("NOVAOFFICE_DATA_DIR") is { Length: > 0 } customData)
            appId += "." + Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(
                System.Text.Encoding.UTF8.GetBytes(Path.GetFullPath(customData).ToUpperInvariant())))[..10];
        _singleInstance = new SingleInstance(appId);
        if (!_singleInstance.IsFirstInstance)
        {
            // Las rutas relativas lo son respecto a esta instancia, no a la que ya está abierta.
            var args = e.Args.Where(a => a.Trim().Length > 0).Select(a => a.StartsWith("--", StringComparison.Ordinal) ? a : Path.GetFullPath(a)).ToArray();
            if (!_singleInstance.SendToFirstInstance(args))
            {
                // No se abre una segunda copia: compartiría la carpeta de recuperación.
                Localizer.Instance.Initialize(Path.Combine(AppContext.BaseDirectory, "Languages"), "es");
                MessageBox.Show(Localizer.Instance["Error_AlreadyRunning"], Localizer.Instance["App_Title"],
                    MessageBoxButton.OK, MessageBoxImage.Warning);
            }
            Shutdown();
            return;
        }

        // Compilación JIT en paralelo guiada por un perfil del arranque anterior: los siguientes
        // inicios compilan de antemano, en otros núcleos, el código que se va a necesitar.
        EnableStartupProfile();

        // 2) Servicios del núcleo (limpieza tras apagón, base de datos, autoguardado…).
        var startup = System.Diagnostics.Stopwatch.StartNew();
        _core = new CoreServices(AppPaths.CreateDefault());
        var tCore = startup.ElapsedMilliseconds;
        Localizer.Instance.Initialize(Path.Combine(AppContext.BaseDirectory, "Languages"), _core.Settings.Current.UiLanguage);
        Theme.Apply(_core.Settings.Current.Theme);
        var proofing = RegisterModules(_core, this);
        var tModules = startup.ElapsedMilliseconds;

        // Asistente de IA: si no hay modelo, la suite funciona igual y el panel lo explica.
        var core = _core;
        var ai = _ai = new AiService(() => core.Settings.Current);
        _aiGrammar = new AiGrammarChecker(ai,
            () => core.Settings.Current is { AiBackgroundGrammar: true, BackgroundGrammarEnabled: true } && ai.IsConfigured && ai.IsLocal,
            paragraphs => proofing.RefreshParagraphs(paragraphs));
        proofing.ExtraGrammar = _aiGrammar;

        DispatcherUnhandledException += OnDispatcherUnhandledException;
        AppDomain.CurrentDomain.UnhandledException += OnDomainUnhandledException;
        TaskScheduler.UnobservedTaskException += (_, args) =>
        {
            AppLog.Error("Tarea no observada", args.Exception);
            args.SetObserved();
        };

        // 3) Ventana principal.
        var dialogs = new DialogService();
        _main = new MainViewModel(_core, dialogs, Theme, _ai);
        var tViewModel = startup.ElapsedMilliseconds;
        var window = new MainWindow(_main);
        var tWindow = startup.ElapsedMilliseconds;
        window.ContentRendered += (_, _) =>
            AppLog.Info($"Arranque: núcleo {tCore} ms, módulos {tModules - tCore} ms, inicio {tViewModel - tModules} ms, ventana {tWindow - tViewModel} ms, primer dibujo {startup.ElapsedMilliseconds - tWindow} ms, total {startup.ElapsedMilliseconds} ms");
        window.SourceInitialized += (_, _) => Theme.ApplyTitleBar(window);
        MainWindow = window;
        window.Show();

        _core.AutoSave.Start();
        _singleInstance.ArgumentsReceived += (_, args) => Dispatcher.BeginInvoke(() => HandleArguments(args, activate: true));
        _singleInstance.StartListening();

        // 4) Lo que no es imprescindible para pintar la ventana se hace después (arranque rápido).
        Dispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, async () =>
        {
            ShowRecoveryIfNeeded();
            await _main.ReopenLastSessionAsync();
            HandleArguments(e.Args, activate: false);
            await _main.CheckForUpdatesAsync();
        });
    }

    private static void EnableStartupProfile()
    {
        try
        {
            var root = Environment.GetEnvironmentVariable("NOVAOFFICE_DATA_DIR") is { Length: > 0 } custom
                ? custom
                : Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NovaOffice");
            var folder = Path.Combine(root, "Cache");
            Directory.CreateDirectory(folder);
            System.Runtime.ProfileOptimization.SetProfileRoot(folder);
            System.Runtime.ProfileOptimization.StartProfile("arranque.jitprofile");
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // Sin perfil el arranque es igual de correcto, sólo un poco más lento.
        }
    }

    /// <summary>Registra las aplicaciones incluidas en esta compilación.</summary>
    private static ProofingService RegisterModules(CoreServices core, App app)
    {
        // Revisión compartida: el diccionario se carga en segundo plano para no retrasar el arranque.
        var proofing = new ProofingService(Path.Combine(AppContext.BaseDirectory, "Dictionaries"), core.Dictionary, core.Settings.Current);
        core.Settings.SettingsChanged += (_, settings) => proofing.ApplySettings(settings);

        core.Modules.Register(new WriterModule(new WriterServices
        {
            Proofing = proofing,
            Settings = () => core.Settings.Current,
            SaveSettings = core.Settings.Save,
            ShowDocument = document => app._main?.ShowDocument(document),
        }));

        core.Modules.Register(new CalcModule(new CalcServices
        {
            Proofing = proofing,
            Settings = () => core.Settings.Current,
            SaveSettings = core.Settings.Save,
        }));

        core.Modules.Register(new SlidesModule(new SlidesServices
        {
            Proofing = proofing,
            Settings = () => core.Settings.Current,
            SaveSettings = core.Settings.Save,
        }));

        core.Modules.Register(new PdfModule(new PdfServices
        {
            Proofing = proofing,
            Settings = () => core.Settings.Current,
            SaveSettings = core.Settings.Save,
            ConvertSuiteFile = path => ConvertToPdfAsync(core, path),
            OpenInSuite = path => app._main?.OpenPathAsync(path) ?? Task.CompletedTask,
        }));
        return proofing;
    }

    /// <summary>
    /// Convierte un documento de la suite en PDF con su propio módulo (lo abre sin mostrarlo,
    /// lo exporta con las opciones predeterminadas y lo cierra). Lo usa NovaPDF para "Crear PDF".
    /// </summary>
    private static async Task<byte[]> ConvertToPdfAsync(CoreServices core, string path)
    {
        var module = core.Modules.FindForFile(path) ?? throw new NotSupportedException($"No se puede convertir «{Path.GetFileName(path)}» a PDF.");
        var document = await module.OpenAsync(path, CancellationToken.None);
        try
        {
            if (document is not IPdfExportable exportable) throw new NotSupportedException($"«{Path.GetFileName(path)}» no se puede convertir a PDF.");
            return await exportable.ExportPdfAsync(new PdfExportOptions { CalcScope = "workbook" }, CancellationToken.None);
        }
        finally
        {
            if (document is IDisposable disposable) disposable.Dispose();
        }
    }

    private void ShowRecoveryIfNeeded()
    {
        var recovery = _main!.HomeTab.Recovery;
        recovery.Refresh();
        if (recovery.Items.Count == 0) return;

        new RecoveryWindow(recovery) { Owner = MainWindow }.ShowDialog();
    }

    private async void HandleArguments(string[] args, bool activate)
    {
        if (activate && MainWindow is not null)
        {
            if (MainWindow.WindowState == WindowState.Minimized) MainWindow.WindowState = WindowState.Normal;
            MainWindow.Activate();
        }

        foreach (var arg in args.Where(a => !a.StartsWith("--", StringComparison.Ordinal)))
            await _main!.OpenPathAsync(arg);
    }

    /// <summary>Windows se está apagando o cerrando sesión: última copia de recuperación sin preguntas.</summary>
    protected override void OnSessionEnding(SessionEndingCancelEventArgs e)
    {
        base.OnSessionEnding(e);
        if (_main is null || _core is null) return;
        _main.IsWindowsSessionEnding = true;
        FlushRecovery(TimeSpan.FromSeconds(4));
    }

    protected override void OnExit(ExitEventArgs e)
    {
        _aiGrammar?.Dispose();
        if (_core is not null)
        {
            // Cierre normal: se detiene el autoguardado y se marca la sesión como limpia.
            // Los documentos que el usuario no cerró (apagado de Windows) conservan su recuperación.
            Task.Run(async () => await _core.DisposeAsync()).Wait(TimeSpan.FromSeconds(5));
        }
        _singleInstance?.Dispose();
        base.OnExit(e);
    }

    private void OnDispatcherUnhandledException(object sender, DispatcherUnhandledExceptionEventArgs e)
    {
        AppLog.Error("Excepción no controlada en la interfaz", e.Exception);
        FlushRecovery(TimeSpan.FromSeconds(3));
        MessageBox.Show(Localizer.Instance.Format("Error_Unexpected", e.Exception.Message),
            Localizer.Instance["App_Title"], MessageBoxButton.OK, MessageBoxImage.Error);
        e.Handled = true; // la aplicación sigue funcionando
    }

    private void OnDomainUnhandledException(object sender, UnhandledExceptionEventArgs e)
    {
        AppLog.Error("Excepción fatal", e.ExceptionObject as Exception);
        FlushRecovery(TimeSpan.FromSeconds(3));
    }

    /// <summary>
    /// Fuerza una ronda de autoguardado con límite de tiempo. Los documentos se leen en el hilo de la
    /// interfaz: si se llama desde él no se puede bloquear, así que se siguen atendiendo sus mensajes
    /// mientras se espera (si no, la copia de emergencia nunca llegaría a escribirse).
    /// </summary>
    private void FlushRecovery(TimeSpan timeout)
    {
        if (_core is null) return;
        try
        {
            var task = Task.Run(() => _core.AutoSave.SaveNowAsync());
            if (Dispatcher.CheckAccess() && !Dispatcher.HasShutdownStarted)
            {
                var frame = new DispatcherFrame();
                task.ContinueWith(_ => frame.Continue = false, TaskScheduler.Default);
                using var limit = new Timer(_ => frame.Continue = false, null, timeout, Timeout.InfiniteTimeSpan);
                Dispatcher.PushFrame(frame);
                if (task.IsFaulted) AppLog.Error("No se pudo completar el autoguardado de emergencia", task.Exception);
                else if (!task.IsCompleted) AppLog.Warn("El autoguardado de emergencia no terminó a tiempo");
            }
            else task.Wait(timeout);
        }
        catch (InvalidOperationException ex)
        {
            // El error llegó durante el dibujo de la ventana: ahí WPF no permite atender mensajes.
            AppLog.Error("Autoguardado de emergencia aplazado", ex);
        }
        catch (AggregateException ex)
        {
            AppLog.Error("No se pudo completar el autoguardado de emergencia", ex);
        }
    }
}
