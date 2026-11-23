using System.Windows;
using NovaOffice.App.ViewModels;

namespace NovaOffice.App.Views;

/// <summary>Diálogo de "Documentos recuperados" que aparece al arrancar tras un cierre inesperado.</summary>
public partial class RecoveryWindow : Window
{
    private readonly RecoveryViewModel _viewModel;

    public RecoveryWindow(RecoveryViewModel viewModel)
    {
        InitializeComponent();
        _viewModel = viewModel;
        DataContext = viewModel;
        viewModel.AllHandled += OnAllHandled;
        Closed += (_, _) => viewModel.AllHandled -= OnAllHandled;
        SourceInitialized += (_, _) => ((App)Application.Current).Theme.ApplyTitleBar(this);
    }

    private void OnAllHandled(object? sender, EventArgs e) => Close();

    /// <summary>"Decidir después": los documentos siguen disponibles en Inicio → Recuperados.</summary>
    private void OnLater(object sender, RoutedEventArgs e) => Close();
}
