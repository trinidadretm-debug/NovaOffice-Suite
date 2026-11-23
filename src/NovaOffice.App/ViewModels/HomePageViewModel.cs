using System.Collections.ObjectModel;
using System.Windows.Media;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using NovaOffice.App.Services;
using NovaOffice.Core;
using NovaOffice.Core.Data;
using NovaOffice.Core.Localization;
using NovaOffice.Core.Modules;

namespace NovaOffice.App.ViewModels;

public sealed class ModuleTileViewModel
{
    public ModuleTileViewModel(ModuleDescriptor module, bool isAvailable)
    {
        Module = module;
        IsAvailable = isAvailable;
    }

    public ModuleDescriptor Module { get; }
    public bool IsAvailable { get; }
    public string Label => Module.NewDocumentLabel;
    public string Name => Module.Name;
    public string Glyph => Module.Glyph;
    public Brush Accent => BrushCache.FromHex(Module.AccentColor);
    public Brush AccentSoft => BrushCache.Soft(Module.AccentColor);
    public string PhaseBadge => Localizer.Instance.Format("Home_PhaseBadge", Module.DeliveryPhase);
}

public sealed class TemplateItemViewModel
{
    public TemplateItemViewModel(TemplateInfo template)
    {
        Template = template;
        Module = KnownModules.Find(template.ModuleId) ?? KnownModules.Writer;
    }

    public TemplateInfo Template { get; }
    public ModuleDescriptor Module { get; }
    public string Name => Template.Name;
    public string Category => Template.Category;
    public string Description => Template.Description;
    public bool IsUserTemplate => !Template.IsBuiltIn;
    public string Glyph => Module.Glyph;
    public Brush Accent => BrushCache.FromHex(Module.AccentColor);
    public Brush AccentSoft => BrushCache.Soft(Module.AccentColor, 0x18);
}

public sealed class RecentItemViewModel
{
    public RecentItemViewModel(RecentDocument recent)
    {
        Recent = recent;
        Module = KnownModules.Find(recent.ModuleId) ?? KnownModules.Writer;
        Exists = recent.Exists;
    }

    public RecentDocument Recent { get; }
    public ModuleDescriptor Module { get; }
    public bool Exists { get; }
    public string Name => Recent.DisplayName;
    public string Folder => Recent.Folder;
    public string ModuleName => Module.Name;
    public string Opened => FormatWhen(Recent.LastOpenedLocal);
    public bool Pinned => Recent.Pinned;
    public string PinGlyph => Pinned ? "" : "";
    public string PinToolTip => Localizer.Instance[Pinned ? "Recent_Unpin" : "Recent_Pin"];
    public string Glyph => Module.Glyph;
    public Brush Accent => BrushCache.FromHex(Module.AccentColor);

    private static string FormatWhen(DateTime local)
    {
        var L = Localizer.Instance;
        var today = DateTime.Today;
        if (local.Date == today) return L.Format("When_Today", local.ToString("t"));
        if (local.Date == today.AddDays(-1)) return L.Format("When_Yesterday", local.ToString("t"));
        return local.ToString("d MMM yyyy");
    }
}

/// <summary>Página principal: saludo, creación rápida, plantillas y documentos recientes.</summary>
public sealed partial class HomePageViewModel : ObservableObject
{
    private readonly CoreServices _core;
    private readonly DialogService _dialogs;
    private readonly MainViewModel _main;
    private List<RecentItemViewModel> _allRecent = new();

    public HomePageViewModel(CoreServices core, DialogService dialogs, MainViewModel main)
    {
        _core = core;
        _dialogs = dialogs;
        _main = main;
        _core.Recent.Changed += (_, _) => System.Windows.Application.Current.Dispatcher.BeginInvoke(LoadRecent);
        _core.Settings.SettingsChanged += (_, _) => OnPropertyChanged(nameof(ProtectionText));
        Localizer.Instance.PropertyChanged += (_, _) => Refresh();
        Refresh();
    }

    public ObservableCollection<ModuleTileViewModel> Modules { get; } = new();
    public ObservableCollection<TemplateItemViewModel> Templates { get; } = new();
    public ObservableCollection<RecentItemViewModel> Recent { get; } = new();

    [ObservableProperty] private string _searchText = "";
    [ObservableProperty] private bool _hasRecent;

    public string Greeting
    {
        get
        {
            var hour = DateTime.Now.Hour;
            var key = hour < 12 ? "Home_GreetingMorning" : hour < 19 ? "Home_GreetingAfternoon" : "Home_GreetingEvening";
            return Localizer.Instance[key];
        }
    }

    public string ProtectionText => Localizer.Instance.Format("Home_Protection",
        _core.Settings.Current.AutoSaveIntervalSeconds, _core.Settings.Current.MaxVersionsPerDocument);

    public bool ShowCrashBanner => _core.Session.PreviousSessionEndedUnexpectedly && (_main.HomeTab?.Recovery.Items.Count ?? 0) > 0;

    public string CrashBannerText => Localizer.Instance.Format("Home_CrashBanner", (_main.HomeTab?.Recovery.Items.Count ?? 0));

    public void Refresh()
    {
        Modules.Clear();
        foreach (var module in KnownModules.All)
            Modules.Add(new ModuleTileViewModel(module, _core.Modules.IsAvailable(module.Id)));

        Templates.Clear();
        foreach (var template in _core.Templates.GetAll())
            Templates.Add(new TemplateItemViewModel(template));

        LoadRecent();
        OnPropertyChanged(nameof(Greeting));
        OnPropertyChanged(nameof(ProtectionText));
        NotifyRecoveryChanged();
    }

    public void NotifyRecoveryChanged()
    {
        OnPropertyChanged(nameof(ShowCrashBanner));
        OnPropertyChanged(nameof(CrashBannerText));
    }

    partial void OnSearchTextChanged(string value) => ApplyFilter();

    private void LoadRecent()
    {
        _allRecent = _core.Recent.GetRecent(100).Select(r => new RecentItemViewModel(r)).ToList();
        ApplyFilter();
    }

    private void ApplyFilter()
    {
        var term = SearchText.Trim();
        Recent.Clear();
        foreach (var item in _allRecent.Where(r => term.Length == 0
                     || r.Name.Contains(term, StringComparison.CurrentCultureIgnoreCase)
                     || r.Folder.Contains(term, StringComparison.CurrentCultureIgnoreCase)))
            Recent.Add(item);
        HasRecent = _allRecent.Count > 0;
    }

    [RelayCommand]
    private void CreateNew(ModuleTileViewModel tile) => _main.CreateNew(tile.Module.Id, null);

    [RelayCommand]
    private void UseTemplate(TemplateItemViewModel item) => _main.CreateNew(item.Template.ModuleId, item.Template);

    [RelayCommand]
    private void AddTemplate()
    {
        var files = _dialogs.PickFilesToOpen(KnownModules.AllSupportedFilter, _core.Settings.Current.DefaultFolder);
        foreach (var file in files)
        {
            try
            {
                _core.Templates.AddUserTemplate(Path.GetFileNameWithoutExtension(file), file, _core.Paths.Templates);
            }
            catch (Exception ex) when (ex is IOException or NotSupportedException or UnauthorizedAccessException)
            {
                _dialogs.Error(ex.Message);
            }
        }
        Refresh();
    }

    [RelayCommand]
    private void RemoveTemplate(TemplateItemViewModel item)
    {
        if (!item.IsUserTemplate) return;
        if (!_dialogs.Confirm(Localizer.Instance.Format("Template_RemoveConfirm", item.Name))) return;
        _core.Templates.RemoveUserTemplate(item.Template.Id);
        Refresh();
    }

    [RelayCommand]
    private async Task OpenRecent(RecentItemViewModel item)
    {
        if (!item.Exists)
        {
            if (_dialogs.Confirm(Localizer.Instance.Format("Recent_MissingConfirm", item.Recent.Path)))
                _core.Recent.Remove(item.Recent.Path);
            return;
        }
        await _main.OpenPathAsync(item.Recent.Path);
    }

    [RelayCommand]
    private void TogglePin(RecentItemViewModel item) => _core.Recent.SetPinned(item.Recent.Path, !item.Pinned);

    [RelayCommand]
    private void RemoveRecent(RecentItemViewModel item) => _core.Recent.Remove(item.Recent.Path);

    [RelayCommand]
    private void RevealRecent(RecentItemViewModel item) =>
        _dialogs.RevealInExplorer(item.Exists ? item.Recent.Path : item.Folder);

    [RelayCommand]
    private void ClearRecent()
    {
        if (_dialogs.Confirm(Localizer.Instance["Recent_ClearConfirm"])) _core.Recent.ClearUnpinned();
    }

    [RelayCommand]
    private void ShowRecovery() => _main.HomeTab.IsRecoveryPage = true;
}

