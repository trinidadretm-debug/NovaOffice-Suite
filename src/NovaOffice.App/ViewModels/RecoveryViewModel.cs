using System.Collections.ObjectModel;
using System.Windows.Media;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using NovaOffice.App.Services;
using NovaOffice.Core;
using NovaOffice.Core.Localization;
using NovaOffice.Core.Modules;
using NovaOffice.Core.Recovery;
using NovaOffice.Core.Storage;

namespace NovaOffice.App.ViewModels;

public sealed class SnapshotOption
{
    public SnapshotOption(RecoverySnapshot snapshot, bool isLatest)
    {
        Snapshot = snapshot;
        var size = snapshot.Size < 1024 * 1024
            ? $"{Math.Max(1, snapshot.Size / 1024)} KB"
            : $"{snapshot.Size / (1024.0 * 1024):0.0} MB";
        Label = $"{snapshot.SavedAtLocal:dd/MM/yyyy  HH:mm:ss}  ·  {size}"
                + (isLatest ? "  ·  " + Localizer.Instance["Recovery_Latest"] : "");
    }

    public RecoverySnapshot Snapshot { get; }
    public string Label { get; }
}

public sealed partial class RecoveredItemViewModel : ObservableObject
{
    public RecoveredItemViewModel(RecoveredDocument document, bool moduleAvailable)
    {
        Document = document;
        Module = KnownModules.Find(document.ModuleId) ?? KnownModules.Writer;
        IsModuleAvailable = moduleAvailable;
        Versions = document.Snapshots.Select((s, i) => new SnapshotOption(s, i == 0)).ToList();
        _selectedVersion = Versions[0];
    }

    public RecoveredDocument Document { get; }
    public ModuleDescriptor Module { get; }
    public bool IsModuleAvailable { get; }
    public IReadOnlyList<SnapshotOption> Versions { get; }
    public string Name => Document.DisplayName;
    public string Glyph => Module.Glyph;
    public Brush Accent => BrushCache.FromHex(Module.AccentColor);
    public Brush AccentSoft => BrushCache.Soft(Module.AccentColor);
    public string LastSaved => Localizer.Instance.Format("Recovery_LastSaved", Document.Latest.SavedAtLocal.ToString("g"),
        Versions.Count);

    public string OriginalText => Document.OriginalPath is null
        ? Localizer.Instance["Recovery_NeverSaved"]
        : Localizer.Instance.Format("Recovery_Original", Document.OriginalPath);

    public string RestoreToolTip => IsModuleAvailable
        ? Localizer.Instance["Recovery_RestoreHint"]
        : Localizer.Instance.Format("Module_ComingSoon", Module.Name, Module.DeliveryPhase);

    [ObservableProperty] private SnapshotOption _selectedVersion;
}

/// <summary>
/// "Documentos recuperados": se muestra como diálogo al arrancar tras un cierre inesperado
/// y también como página en la pestaña Inicio.
/// </summary>
public sealed partial class RecoveryViewModel : ObservableObject
{
    private readonly CoreServices _core;
    private readonly DialogService _dialogs;
    private readonly MainViewModel _main;

    public RecoveryViewModel(CoreServices core, DialogService dialogs, MainViewModel main)
    {
        _core = core;
        _dialogs = dialogs;
        _main = main;
        Refresh();
    }

    public ObservableCollection<RecoveredItemViewModel> Items { get; } = new();

    [ObservableProperty] private bool _isEmpty = true;

    public bool WasUnexpectedShutdown => _core.Session.PreviousSessionEndedUnexpectedly;

    public string Title => Localizer.Instance[WasUnexpectedShutdown ? "Recovery_Title" : "Recovery_TitleNormal"];

    public string Subtitle => Localizer.Instance[WasUnexpectedShutdown ? "Recovery_Subtitle" : "Recovery_SubtitleNormal"];

    /// <summary>Lo pide la ventana de diálogo para cerrarse cuando ya no queda nada.</summary>
    public event EventHandler? AllHandled;

    public void Refresh()
    {
        Items.Clear();
        foreach (var doc in _core.Recovery.GetRecoverableDocuments(_core.AutoSave.OpenDocumentIds))
            Items.Add(new RecoveredItemViewModel(doc, _core.Modules.IsAvailable(doc.ModuleId)));
        IsEmpty = Items.Count == 0;
        _main.ReportRecoveryCount(Items.Count);
    }

    [RelayCommand]
    private async Task Restore(RecoveredItemViewModel item)
    {
        if (!item.IsModuleAvailable)
        {
            _dialogs.Info(item.RestoreToolTip);
            return;
        }

        var restored = await _main.OpenRecoveredAsync(item.Document, item.SelectedVersion.Snapshot);
        if (restored) Remove(item);
    }

    [RelayCommand]
    private async Task RestoreAll()
    {
        foreach (var item in Items.Where(i => i.IsModuleAvailable).ToList())
            await Restore(item);
    }

    /// <summary>Guarda la instantánea elegida como archivo normal (funciona aunque el módulo no esté).</summary>
    [RelayCommand]
    private async Task SaveCopy(RecoveredItemViewModel item)
    {
        var snapshotPath = item.Document.GetSnapshotPath(item.SelectedVersion.Snapshot);
        var extension = Path.GetExtension(snapshotPath);
        var suggested = item.Document.OriginalPath is not null
            ? Path.GetFileNameWithoutExtension(item.Document.OriginalPath) + " (" + Localizer.Instance["Recovery_Suffix"] + ")"
            : item.Name;
        var folder = item.Document.OriginalPath is not null
            ? Path.GetDirectoryName(item.Document.OriginalPath)!
            : _core.Settings.Current.DefaultFolder;
        var filter = $"{item.Module.Name} (*{extension})|*{extension}";

        var target = _dialogs.PickSavePath(filter, folder, suggested);
        if (target is null) return;

        try
        {
            await AtomicFileWriter.CopyAsync(snapshotPath, target);
            _core.Recent.Touch(target, item.Document.ModuleId);
            _core.Recovery.Discard(item.Document.DocumentId);
            Remove(item);
            _dialogs.Info(Localizer.Instance.Format("Recovery_CopySaved", target));
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            AppLog.Error("No se pudo guardar la copia recuperada", ex);
            _dialogs.Error(ex.Message);
        }
    }

    [RelayCommand]
    private void Discard(RecoveredItemViewModel item)
    {
        if (!_dialogs.Confirm(Localizer.Instance.Format("Recovery_DiscardConfirm", item.Name, item.Versions.Count)))
            return;
        _core.Recovery.Discard(item.Document.DocumentId);
        Remove(item);
    }

    [RelayCommand]
    private void OpenRecoveryFolder() => _dialogs.RevealInExplorer(_core.Paths.Recovery);

    private void Remove(RecoveredItemViewModel item)
    {
        Items.Remove(item);
        IsEmpty = Items.Count == 0;
        _main.ReportRecoveryCount(Items.Count);
        if (IsEmpty) AllHandled?.Invoke(this, EventArgs.Empty);
    }
}
