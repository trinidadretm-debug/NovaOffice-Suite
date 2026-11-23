using System.Windows.Controls;

namespace NovaOffice.App.Views;

public partial class SettingsView : UserControl
{
    public SettingsView() => InitializeComponent();

    private void OnAiKeyChanged(object sender, System.Windows.RoutedEventArgs e)
    {
        if (DataContext is ViewModels.SettingsViewModel vm) vm.AiApiKeyInput = AiKeyBox.Password;
    }
}
