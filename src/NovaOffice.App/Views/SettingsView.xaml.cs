using System.Windows.Controls;

namespace NovaOffice.App.Views;

public partial class SettingsView : UserControl
{
    public SettingsView()
    {
        InitializeComponent();
        DataContextChanged += (_, e) =>
        {
            if (e.OldValue is ViewModels.SettingsViewModel old) old.AiKeyInputCleared -= OnAiKeyCleared;
            if (e.NewValue is ViewModels.SettingsViewModel vm) vm.AiKeyInputCleared += OnAiKeyCleared;
        };
    }

    private void OnAiKeyCleared(object? sender, EventArgs e) => AiKeyBox.Clear();

    private void OnAiKeyChanged(object sender, System.Windows.RoutedEventArgs e)
    {
        if (DataContext is ViewModels.SettingsViewModel vm) vm.AiApiKeyInput = AiKeyBox.Password;
    }
}
