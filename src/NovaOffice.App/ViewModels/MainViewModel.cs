using System.Collections.ObjectModel;
using System.Windows;
using System.Windows.Input;
using System.Windows.Threading;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using NovaOffice.App.Services;
using NovaOffice.App.Assistant;
using NovaOffice.AI;
using NovaOffice.Core;
using NovaOffice.Core.Data;
using NovaOffice.Core.Localization;
using NovaOffice.Core.Modules;
using NovaOffice.Core.Platform;
using NovaOffice.Core.Recovery;
using NovaOffice.Core.Storage;

namespace NovaOffice.App.ViewModels;

/// <summary>
/// Shell de la suite: pestañas, apertura/guardado de documentos, barra de estado.
/// Toda la protección de datos (autoguardado, versiones, recuperación) pasa por aquí
/// para que los cuatro módulos se comporten igual.
/// </summary>
public sealed partial class MainViewModel : ObservableObject
{
    private readonly CoreServices _core;
    private readonly DialogService _dialogs;
    private readonly DispatcherTimer _statusTimer;
    private static Localizer L => Localizer.Instance;

    public MainViewModel(CoreServices core, DialogService dialogs, ThemeService theme, AiService ai)
    {
        _core = core;
        _dialogs = dialogs;
        Assistant = new AssistantViewModel(new AiTasks(ai), ShowSettings, AssistantSources);
        AssistantRequests.Requested += OnAssistantRequested;

        var recovery = new RecoveryViewModel(core, dialogs, this);
        var settings = new SettingsViewModel(core, dialogs, theme, ai);
        HomeTab = new HomeTabViewModel(new HomePageViewModel(core, dialogs, this), recovery, settings);
        Tabs.Add(HomeTab);
        _selectedTab = HomeTab;

        _core.AutoSave.StatusChanged += (_, e) =>
            Application.Current.Dispatcher.BeginInvoke(() => UpdateAutoSaveStatus(e.State, e.Error));
        _core.Settings.SettingsChanged += (_, _) => UpdateAutoSaveStatus(_core.AutoSave.State, null);
        L.PropertyChanged += (_, _) =>
        {
            UpdateAutoSaveStatus(_core.AutoSave.State, null);
            OnPropertyChanged(nameof(DocumentsText));
            OnPropertyChanged(nameof(RecoveryBadge));
        };

        // Refresca "hace N s" en la barra de estado.
        _statusTimer = new DispatcherTimer(TimeSpan.FromSeconds(5), DispatcherPriority.Background,
            (_, _) => UpdateAutoSaveStatus(_core.AutoSave.State, _lastError), Application.Current.Dispatcher);
        UpdateAutoSaveStatus(AutoSaveState.Idle, null);
    }

    public ObservableCollection<TabViewModel> Tabs { get; } = new();

    // ───────────────────────────── Avisos bajo las pestañas ─────────────────────────────

    private UpdateInfo? _update;

    public string NoticeText => ActiveDocument?.LossNotice is { Length: > 0 } loss ? loss
        : _update is { } update ? L.Format("Update_Notice", update.Version) : "";
    public bool HasNotice => NoticeText.Length > 0;
    public bool NoticeHasLink => _update is not null && ActiveDocument?.LossNotice is not { Length: > 0 };

    private void NotifyNotice()
    {
        OnPropertyChanged(nameof(NoticeText));
        OnPropertyChanged(nameof(HasNotice));
        OnPropertyChanged(nameof(NoticeHasLink));
    }

    [RelayCommand]
    private void DismissNotice()
    {
        if (ActiveDocument is { LossNotice.Length: > 0 } tab) tab.LossNotice = "";
        else _update = null;
        NotifyNotice();
    }

    [RelayCommand]
    private void OpenUpdatePage()
    {
        if (_update is null) return;
        System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(_update.Page) { UseShellExecute = true });
        _update = null;
        NotifyNotice();
    }

    /// <summary>Sólo si el usuario lo activó. Sin conexión no se dice nada.</summary>
    public async Task CheckForUpdatesAsync()
    {
        if (!_core.Settings.Current.CheckForUpdates) return;
        _update = await UpdateChecker.CheckAsync(typeof(MainViewModel).Assembly.GetName().Version!);
        NotifyNotice();
    }

    /// <summary>Vuelve a abrir los documentos de la última sesión que sigan en su sitio.</summary>
    public async Task ReopenLastSessionAsync()
    {
        var s = _core.Settings.Current;
        if (!s.ReopenDocumentsOnStart) return;
        foreach (var path in s.LastSession.ToList())
            if (await Task.Run(() => File.Exists(path))) await OpenPathAsync(path);
    }

    private void RememberSession(IEnumerable<DocumentTabViewModel> documents)
    {
        var s = _core.Settings.Current;
        if (!s.ReopenDocumentsOnStart) return;
        var copy = s.Clone();
        copy.LastSession = documents.Select(d => d.Document.FilePath).OfType<string>().ToList();
        try { _core.Settings.Save(copy); }
        catch (Microsoft.Data.Sqlite.SqliteException ex) { AppLog.Warn("No se pudo recordar la sesión", ex); }
    }

    /// <summary>Muestra un documento creado por otro (por ejemplo, el resultado de combinar correspondencia).</summary>
    public void ShowDocument(IDocumentTab document)
    {
        if (KnownModules.Find(document.ModuleId) is { } descriptor) AddDocument(document, descriptor);
    }

    // ───────────────────────────── Aviso de guardado ─────────────────────────────

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(HasSaveNotice))]
    private string _saveNotice = "";
    [ObservableProperty] private string _saveNoticePath = "";
    public bool HasSaveNotice => SaveNotice.Length > 0;
    private DispatcherTimer? _saveNoticeTimer;

    /// <summary>Confirma en la barra de estado dónde quedó guardado el documento (desaparece sola).</summary>
    private void ShowSaveNotice(string path)
    {
        SaveNotice = "✓ " + L.Format("Status_SavedTo", Path.GetFileName(path));
        SaveNoticePath = path;
        _saveNoticeTimer ??= new DispatcherTimer(TimeSpan.FromSeconds(5), DispatcherPriority.Background,
            (_, _) => { SaveNotice = ""; _saveNoticeTimer!.Stop(); }, Application.Current.Dispatcher);
        _saveNoticeTimer.Stop();
        _saveNoticeTimer.Start();
    }

    // ───────────────────────────── Asistente de IA ─────────────────────────────

    public AssistantViewModel Assistant { get; }

    [ObservableProperty] private bool _isAssistantOpen;

    partial void OnIsAssistantOpenChanged(bool value)
    {
        if (!value) return;
        UpdateAssistantTarget();
        _ = Assistant.RefreshStatus();
    }

    partial void OnSelectedTabChanged(TabViewModel value)
    {
        UpdateAssistantTarget();
        NotifyNotice();
    }

    private void UpdateAssistantTarget()
    {
        if (ActiveDocument is { } doc) Assistant.SetTarget(doc.Document as IAssistantTarget, doc.Module.Id, doc.Title);
        else Assistant.SetTarget(null, "", "");
    }

    [RelayCommand]
    private void ToggleAssistant() => IsAssistantOpen = !IsAssistantOpen;

    /// <summary>Pestaña «IA» de un módulo: se muestra su documento y se abre el panel en la tarea pedida.</summary>
    private async void OnAssistantRequested(IDocumentTab document, string action)
    {
        if (Tabs.OfType<DocumentTabViewModel>().FirstOrDefault(t => ReferenceEquals(t.Document, document)) is { } tab) SelectedTab = tab;
        var wasOpen = IsAssistantOpen;
        IsAssistantOpen = true;
        UpdateAssistantTarget();
        if (!wasOpen) await Assistant.RefreshStatus();
        await Assistant.StartAsync(action);
    }

    /// <summary>Otros documentos abiertos que pueden servir de base (por ejemplo, para crear una presentación).</summary>
    private IReadOnlyList<SourceDocument> AssistantSources() =>
        Tabs.OfType<DocumentTabViewModel>()
            .Where(t => t.Document is IAssistantTarget && !ReferenceEquals(t, ActiveDocument))
            .Select(t => new SourceDocument(t.Title, max => ((IAssistantTarget)t.Document).GetDocumentText(max)))
            .ToList();
    public HomeTabViewModel HomeTab { get; }

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(ActiveDocument), nameof(IsDocumentActive))]
    [NotifyCanExecuteChangedFor(nameof(SaveCommand), nameof(SaveAsCommand), nameof(UndoCommand), nameof(RedoCommand), nameof(ExportPdfCommand))]
    private TabViewModel _selectedTab;

    [ObservableProperty] private string _autoSaveText = "";
    [ObservableProperty] private bool _autoSaveHasError;
    [ObservableProperty] private bool _isDragOver;
    [ObservableProperty] private int _recoveryCount;
    private string? _lastError;

    public DocumentTabViewModel? ActiveDocument => SelectedTab as DocumentTabViewModel;

    public bool IsDocumentActive => ActiveDocument is not null;

    public string DocumentsText => L.Format("Status_Documents", Tabs.Count - 1);

    public string RecoveryBadge => RecoveryCount > 0 ? RecoveryCount.ToString() : "";

    public string ProtectionText => L["Status_Protection"];

    /// <summary>Lo usa el cierre de Windows (apagado/cerrar sesión) para no mostrar preguntas.</summary>
    public bool IsWindowsSessionEnding { get; set; }

    public void ReportRecoveryCount(int count)
    {
        RecoveryCount = count;
        OnPropertyChanged(nameof(RecoveryBadge));
        HomeTab?.Home.NotifyRecoveryChanged();
    }

    // ───────────────────────────── Crear / abrir ─────────────────────────────

    public void CreateNew(string moduleId, TemplateInfo? template)
    {
        var module = RequireModule(moduleId);
        if (module is null) return;

        try
        {
            AddDocument(module.CreateNew(template), module.Descriptor);
        }
        catch (Exception ex) when (ex is IOException or InvalidDataException or NotSupportedException)
        {
            AppLog.Error($"No se pudo crear un documento en {moduleId}", ex);
            _dialogs.Error(ex.Message);
        }
    }

    [RelayCommand]
    private async Task Open()
    {
        var files = _dialogs.PickFilesToOpen(KnownModules.AllSupportedFilter, _core.Settings.Current.DefaultFolder);
        foreach (var file in files) await OpenPathAsync(file);
    }

    public async Task OpenPathAsync(string path)
    {
        path = Path.GetFullPath(path);
        if (!File.Exists(path))
        {
            _dialogs.Error(L.Format("Open_NotFound", path));
            return;
        }

        var existing = Tabs.OfType<DocumentTabViewModel>().FirstOrDefault(t =>
            string.Equals(t.Document.FilePath, path, StringComparison.OrdinalIgnoreCase));
        if (existing is not null)
        {
            SelectedTab = existing;
            return;
        }

        var descriptor = KnownModules.FindByExtension(Path.GetExtension(path));
        if (descriptor is null)
        {
            _dialogs.Error(L.Format("Open_Unsupported", Path.GetExtension(path)));
            return;
        }

        var module = RequireModule(descriptor.Id);
        if (module is null) return;

        // Doble clic repetido mientras un archivo grande se está abriendo: no se abre dos veces.
        if (!_opening.Add(path)) return;
        try
        {
            // Restos de un guardado que un apagón interrumpió junto a este archivo.
            AtomicFileWriter.CleanupOrphanTempFiles(Path.GetDirectoryName(path)!, recursive: false);
            var document = await module.OpenAsync(path, CancellationToken.None);
            var tab = AddDocument(document, descriptor);
            _core.Recent.Touch(path, descriptor.Id);
            // Las plantillas se abren como documento nuevo (sin ruta): su archivo no se sobrescribe.
            if (document.FilePath is not null) tab.SetLosses(await Task.Run(() => OfficeLossScanner.Scan(path)));
            NotifyNotice();
        }
        catch (OperationCanceledException)
        {
            // El usuario canceló (por ejemplo, la contraseña de un PDF).
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            AppLog.Error($"No se pudo abrir {path}", ex);
            _dialogs.Error(L.Format("Open_Failed", Path.GetFileName(path), ex.Message));
        }
        finally
        {
            _opening.Remove(path);
        }
    }

    private readonly HashSet<string> _opening = new(StringComparer.OrdinalIgnoreCase);

    public async Task<bool> OpenRecoveredAsync(RecoveredDocument recovered, RecoverySnapshot snapshot)
    {
        var module = RequireModule(recovered.ModuleId);
        if (module is null) return false;

        try
        {
            var document = await module.OpenRecoveredAsync(recovered.GetSnapshotPath(snapshot), recovered.OriginalPath,
                recovered.DisplayName, CancellationToken.None);
            AddDocument(document, module.Descriptor);

            // Se asegura una copia del documento restaurado antes de borrar la recuperación antigua.
            await _core.AutoSave.SaveNowAsync();
            if (_core.AutoSave.HasSafeCopy(document)) _core.Recovery.Discard(recovered.DocumentId);
            return true;
        }
        catch (Exception ex) when (ex is IOException or InvalidDataException or UnauthorizedAccessException
                                       or NotSupportedException or FormatException)
        {
            AppLog.Error($"No se pudo restaurar {recovered.DisplayName}", ex);
            _dialogs.Error(L.Format("Open_Failed", recovered.DisplayName, ex.Message));
            return false;
        }
    }

    private IDocumentModule? RequireModule(string moduleId)
    {
        var module = _core.Modules.Get(moduleId);
        if (module is not null) return module;

        var descriptor = KnownModules.Find(moduleId);
        _dialogs.Info(descriptor is null
            ? L.Format("Open_Unsupported", moduleId)
            : L.Format("Module_ComingSoon", descriptor.Name, descriptor.DeliveryPhase));
        return null;
    }

    private DocumentTabViewModel AddDocument(IDocumentTab document, ModuleDescriptor descriptor)
    {
        var tab = new DocumentTabViewModel(document, descriptor);
        document.UndoRedo.Changed += (_, _) =>
        {
            UndoCommand.NotifyCanExecuteChanged();
            RedoCommand.NotifyCanExecuteChanged();
        };
        _core.AutoSave.Register(document);
        Tabs.Add(tab);
        SelectedTab = tab;
        OnPropertyChanged(nameof(DocumentsText));
        return tab;
    }

    // ───────────────────────────── Guardar ─────────────────────────────

    private bool HasActiveDocument() => ActiveDocument is not null;

    [RelayCommand(CanExecute = nameof(HasActiveDocument))]
    private Task<bool> Save() => SaveTabAsync(ActiveDocument!, forceDialog: false);

    [RelayCommand(CanExecute = nameof(HasActiveDocument))]
    private Task<bool> SaveAs() => SaveTabAsync(ActiveDocument!, forceDialog: true);

    public async Task<bool> SaveTabAsync(DocumentTabViewModel tab, bool forceDialog)
    {
        var path = tab.Document.FilePath;
        // Guardar encima quitaría cosas del original: que lo decida el usuario.
        if (!forceDialog && path is not null && tab.Losses.Count > 0 && !IsTemplateOrForeignFormat(path, tab.Module))
        {
            switch (_dialogs.AskOverwriteWithLosses(Path.GetFileName(path), tab.Losses))
            {
                case SaveChoice.DontSave: forceDialog = true; break; // con otro nombre
                case SaveChoice.Cancel: return false;
            }
        }
        if (forceDialog || path is null || IsTemplateOrForeignFormat(path, tab.Module))
        {
            var folder = path is not null ? Path.GetDirectoryName(path)! : _core.Settings.Current.DefaultFolder;
            var name = Path.GetFileNameWithoutExtension(path ?? tab.Document.DisplayName);
            var filter = tab.Module.FileFilter;
            var nativeTypes = filter.Split('|').Length / 2;
            var exportable = tab.Document as IPdfExportable;
            if (exportable is not null) filter += "|PDF (*.pdf)|*.pdf|PDF/A para archivo (*.pdf)|*.pdf";
            path = _dialogs.PickSavePath(filter, folder, name, out var filterIndex);
            if (path is null) return false;
            if (exportable is not null && (filterIndex > nativeTypes || Path.GetExtension(path).Equals(".pdf", StringComparison.OrdinalIgnoreCase)))
            {
                // Exportar no cambia el documento abierto: sigue siendo .docx/.xlsx/.pptx y conserva su estado.
                await ExportPdfAsync(tab, exportable, Path.ChangeExtension(path, ".pdf"), pdfA: filterIndex == nativeTypes + 2);
                return false;
            }
        }

        // Otra pestaña tiene abierto ese mismo archivo: guardar encima dejaría dos documentos peleando por él.
        if (Tabs.OfType<DocumentTabViewModel>().Any(t => !ReferenceEquals(t, tab)
                && string.Equals(t.Document.FilePath, path, StringComparison.OrdinalIgnoreCase)))
        {
            _dialogs.Error(L.Format("Save_OpenInOtherTab", Path.GetFileName(path)));
            return false;
        }

        try
        {
            await _core.SaveDocumentAsync(tab.Document, path);
            tab.SetLosses(Array.Empty<string>());
            NotifyNotice();
            ShowSaveNotice(path);
            return true;
        }
        catch (OperationCanceledException)
        {
            return false; // por ejemplo, el usuario no dio la contraseña del PDF
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            // El original sigue intacto gracias a la escritura atómica.
            AppLog.Error($"No se pudo guardar {path}", ex);
            _dialogs.Error(L.Format("Save_Failed", Path.GetFileName(path), ex.Message));
            return false;
        }
    }

    [RelayCommand(CanExecute = nameof(HasActiveDocument))]
    private async Task ExportPdf(string? kind)
    {
        if (ActiveDocument is not { Document: IPdfExportable exportable } tab)
        {
            _dialogs.Info(L["Pdf_NotExportable"]);
            return;
        }
        var folder = tab.Document.FilePath is { } current ? Path.GetDirectoryName(current)! : _core.Settings.Current.DefaultFolder;
        var name = Path.GetFileNameWithoutExtension(tab.Document.FilePath ?? tab.Document.DisplayName);
        var path = _dialogs.PickSavePath("PDF (*.pdf)|*.pdf", folder, name);
        if (path is null) return;
        await ExportPdfAsync(tab, exportable, path, kind == "pdfa");
    }

    private async Task ExportPdfAsync(DocumentTabViewModel tab, IPdfExportable exportable, string path, bool pdfA)
    {
        var options = Views.PdfExportDialog.Ask(_dialogs.OwnerWindow, tab.Module.Id, pdfA, exportable.HasSelection, _core.Settings.Current.UserName);
        if (options is null) return;
        // El mismo PDF puede estar abierto en otra pestaña: con cambios no se pisa; sin ellos se vuelve a cargar.
        var stale = Tabs.OfType<DocumentTabViewModel>().FirstOrDefault(t => string.Equals(t.Document.FilePath, path, StringComparison.OrdinalIgnoreCase));
        if (stale is { IsDirty: true })
        {
            _dialogs.Error(L.Format("Save_OpenInOtherTab", Path.GetFileName(path)));
            return;
        }
        try
        {
            Mouse.OverrideCursor = Cursors.Wait;
            var bytes = await exportable.ExportPdfAsync(options, CancellationToken.None);
            if (!options.PdfA && (options.UserPassword.Length > 0 || options.OwnerPassword.Length > 0))
                bytes = NovaOffice.Pdf.Engine.Editing.PdfSecurity.Protect(bytes, new NovaOffice.Pdf.Engine.Editing.PdfProtection(
                    options.UserPassword, options.OwnerPassword, options.AllowPrint, options.AllowCopy, options.AllowEdit, options.AllowEdit, true));
            await AtomicFileWriter.WriteAllBytesAsync(path, bytes, CancellationToken.None);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or InvalidOperationException or InvalidDataException or ArgumentException)
        {
            AppLog.Error($"No se pudo exportar {path}", ex);
            _dialogs.Error(L.Format("Pdf_ExportFailed", Path.GetFileName(path), ex.Message));
            return;
        }
        finally
        {
            Mouse.OverrideCursor = null;
        }
        if (stale is not null) RemoveTab(stale);
        if (options.OpenInNovaPdf || stale is not null)
        {
            await OpenPathAsync(path);
            if (!options.OpenInNovaPdf) SelectedTab = tab;
        }
        else _core.Recent.Touch(path, KnownModules.PdfId);
    }

    /// <summary>
    /// Plantillas (.dotx…) y formatos importados (CSV, TXT, RTF) pasan por "Guardar como" para
    /// no sobrescribir la plantilla ni perder formato sin que el usuario lo decida.
    /// </summary>
    private static bool IsTemplateOrForeignFormat(string path, ModuleDescriptor module) =>
        !string.Equals(Path.GetExtension(path), module.Extensions[0], StringComparison.OrdinalIgnoreCase);

    // ───────────────────────────── Cerrar ─────────────────────────────

    [RelayCommand]
    private async Task CloseTab(TabViewModel? tab)
    {
        tab ??= SelectedTab;
        if (tab is not DocumentTabViewModel doc) return;
        if (!await ConfirmCloseAsync(doc)) return;
        RemoveTab(doc);
    }

    private void RemoveTab(DocumentTabViewModel doc)
    {
        _core.AutoSave.Unregister(doc.Document, discardRecoveryData: true);
        var index = Tabs.IndexOf(doc);
        Tabs.Remove(doc);
        if (doc.Document is IDisposable disposable) disposable.Dispose();
        SelectedTab = Tabs[Math.Clamp(index - 1, 0, Tabs.Count - 1)];
        OnPropertyChanged(nameof(DocumentsText));
    }

    private async Task<bool> ConfirmCloseAsync(DocumentTabViewModel doc)
    {
        if (!doc.IsDirty) return true;
        SelectedTab = doc;
        return _dialogs.AskSaveChanges(doc.Title) switch
        {
            SaveChoice.Save => await SaveTabAsync(doc, forceDialog: false),
            SaveChoice.DontSave => true,
            _ => false,
        };
    }

    /// <summary>Se llama al cerrar la ventana. Devuelve false si el usuario cancela.</summary>
    public async Task<bool> PrepareToExitAsync()
    {
        if (IsWindowsSessionEnding)
        {
            // Windows se apaga: no hay tiempo para preguntas. Se guarda una última copia de
            // recuperación y se conserva para ofrecerla en el próximo arranque.
            await _core.AutoSave.SaveNowAsync();
            // Los que tienen cambios vuelven por la recuperación, no por la sesión.
            RememberSession(Tabs.OfType<DocumentTabViewModel>().Where(d => !d.IsDirty));
            return true;
        }

        var documents = Tabs.OfType<DocumentTabViewModel>().ToList();
        foreach (var doc in documents)
            if (!await ConfirmCloseAsync(doc)) return false;
        // Sólo cuando ya es seguro que se cierra: si cancela a mitad, todos siguen protegidos.
        foreach (var doc in documents) _core.AutoSave.Unregister(doc.Document, discardRecoveryData: true);
        RememberSession(documents);
        return true;
    }

    // ───────────────────────────── Edición y navegación ─────────────────────────────

    private bool CanUndo() => ActiveDocument?.Document.UndoRedo.CanUndo == true;
    private bool CanRedo() => ActiveDocument?.Document.UndoRedo.CanRedo == true;

    [RelayCommand(CanExecute = nameof(CanUndo))]
    private void Undo() => ActiveDocument?.Document.UndoRedo.Undo();

    [RelayCommand(CanExecute = nameof(CanRedo))]
    private void Redo() => ActiveDocument?.Document.UndoRedo.Redo();

    [RelayCommand]
    private void NextTab(string? direction)
    {
        if (Tabs.Count < 2) return;
        var step = direction == "back" ? -1 : 1;
        var index = (Tabs.IndexOf(SelectedTab) + step + Tabs.Count) % Tabs.Count;
        SelectedTab = Tabs[index];
    }

    [RelayCommand]
    private void ShowHome()
    {
        SelectedTab = HomeTab;
        HomeTab.IsHomePage = true;
    }

    [RelayCommand]
    private void ShowSettings()
    {
        SelectedTab = HomeTab;
        HomeTab.IsSettingsPage = true;
    }

    [RelayCommand]
    private void ShowRecovery()
    {
        SelectedTab = HomeTab;
        HomeTab.IsRecoveryPage = true;
    }

    [RelayCommand]
    private async Task SaveRecoveryNow()
    {
        var count = await _core.AutoSave.SaveNowAsync();
        if (count == 0) UpdateAutoSaveStatus(AutoSaveState.Saved, null, forceNow: true);
    }

    // ───────────────────────────── Barra de estado ─────────────────────────────

    private void UpdateAutoSaveStatus(AutoSaveState state, string? error, bool forceNow = false)
    {
        _lastError = error;
        AutoSaveHasError = state == AutoSaveState.Error;
        var interval = (int)_core.AutoSave.Interval.TotalSeconds;
        var last = forceNow ? DateTime.Now : _core.AutoSave.LastSavedLocal;
        AutoSaveText = state switch
        {
            AutoSaveState.Saving => L["Status_AutoSaveSaving"],
            AutoSaveState.Error => L.Format("Status_AutoSaveError", error),
            _ when last is not null => L.Format("Status_AutoSaveSaved", FormatAgo(last.Value), interval),
            _ => L.Format("Status_AutoSaveIdle", interval),
        };
    }

    private static string FormatAgo(DateTime when)
    {
        var seconds = (int)(DateTime.Now - when).TotalSeconds;
        return seconds < 5 ? L["When_Now"]
            : seconds < 60 ? L.Format("When_Seconds", seconds)
            : L.Format("When_Minutes", seconds / 60);
    }
}
