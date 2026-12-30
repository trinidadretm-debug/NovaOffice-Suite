using System.Windows.Media;
using CommunityToolkit.Mvvm.ComponentModel;
using NovaOffice.App.Services;
using NovaOffice.Core.Localization;
using NovaOffice.Core.Modules;

namespace NovaOffice.App.ViewModels;

public abstract partial class TabViewModel : ObservableObject
{
    public abstract string Title { get; }
    public abstract string Glyph { get; }
    public abstract Brush AccentBrush { get; }
    public abstract bool CanClose { get; }
    public virtual string ToolTip => Title;
}

/// <summary>Pestaña fija "Inicio" con la barra lateral y sus páginas.</summary>
public sealed partial class HomeTabViewModel : TabViewModel
{
    public HomeTabViewModel(HomePageViewModel home, RecoveryViewModel recovery, SettingsViewModel settings)
    {
        Home = home;
        Recovery = recovery;
        Settings = settings;
        _currentPage = home;
        Localizer.Instance.PropertyChanged += (_, _) => OnPropertyChanged(nameof(Title));
    }

    public HomePageViewModel Home { get; }
    public RecoveryViewModel Recovery { get; }
    public SettingsViewModel Settings { get; }

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(IsHomePage), nameof(IsRecoveryPage), nameof(IsSettingsPage))]
    private ObservableObject _currentPage;

    public bool IsHomePage
    {
        get => CurrentPage == Home;
        set { if (value) CurrentPage = Home; }
    }

    public bool IsRecoveryPage
    {
        get => CurrentPage == Recovery;
        set { if (value) { Recovery.Refresh(); CurrentPage = Recovery; } }
    }

    public bool IsSettingsPage
    {
        get => CurrentPage == Settings;
        set { if (value) { Settings.Reload(); CurrentPage = Settings; } }
    }

    public override string Title => Localizer.Instance["Nav_Home"];
    public override string Glyph => "";
    public override Brush AccentBrush => BrushCache.FromHex("#4F46E5");
    public override bool CanClose => false;
}

/// <summary>Pestaña de un documento abierto en cualquiera de los módulos.</summary>
public sealed partial class DocumentTabViewModel : TabViewModel
{
    public DocumentTabViewModel(IDocumentTab document, ModuleDescriptor module)
    {
        Document = document;
        Module = module;
        document.StateChanged += (_, _) =>
        {
            OnPropertyChanged(nameof(Title));
            OnPropertyChanged(nameof(ToolTip));
            OnPropertyChanged(nameof(IsDirty));
        };
    }

    public IDocumentTab Document { get; }
    public ModuleDescriptor Module { get; }
    public object View => Document.View;
    public bool IsDirty => Document.IsDirty;

    /// <summary>Lo que el archivo abierto contiene y se perdería al guardar encima. Vacía tras guardar.</summary>
    public IReadOnlyList<string> Losses { get; private set; } = Array.Empty<string>();
    [ObservableProperty] private string _lossNotice = "";

    public void SetLosses(IReadOnlyList<string> losses)
    {
        Losses = losses;
        LossNotice = losses.Count == 0 ? "" : Localizer.Instance.Format("Loss_Notice", Module.Name, string.Join(", ", losses));
    }

    public override string Title => Document.DisplayName;
    public override string ToolTip => Document.FilePath ?? Document.DisplayName;
    public override string Glyph => Module.Glyph;
    public override Brush AccentBrush => BrushCache.FromHex(Module.AccentColor);
    public override bool CanClose => true;
}
