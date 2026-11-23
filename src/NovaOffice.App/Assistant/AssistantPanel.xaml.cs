using System.Collections.Specialized;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;

namespace NovaOffice.App.Assistant;

public partial class AssistantPanel : UserControl
{
    public AssistantPanel(AssistantViewModel viewModel)
    {
        InitializeComponent();
        DataContext = viewModel;
        ViewModel = viewModel;
        // Sin documento: mensaje en lugar de las pestañas.
        NoDocument.SetBinding(VisibilityProperty, new Binding(nameof(AssistantViewModel.HasTarget)) { Converter = new InverseVisibilityConverter() });
        viewModel.Messages.CollectionChanged += (_, e) =>
        {
            if (e.Action == NotifyCollectionChangedAction.Add) Dispatcher.BeginInvoke(() => ChatScroll.ScrollToEnd());
        };
        viewModel.PropertyChanged += (_, e) =>
        {
            if (e.PropertyName == nameof(AssistantViewModel.StreamingAnswer)) ChatScroll.ScrollToEnd();
        };
    }

    public AssistantViewModel ViewModel { get; }

    private void OnChatKey(object sender, KeyEventArgs e)
    {
        if (e.Key != Key.Enter || Keyboard.Modifiers.HasFlag(ModifierKeys.Shift)) return;
        e.Handled = true;
        if (ViewModel.SendChatCommand.CanExecute(null)) ViewModel.SendChatCommand.Execute(null);
    }

    private void OnSourcesOpened(object sender, EventArgs e) => ViewModel.RefreshSourcesCommand.Execute(null);
}

public sealed class InverseBoolConverter : IValueConverter
{
    public object Convert(object? value, Type targetType, object? parameter, CultureInfo culture) => value is not true;
    public object ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture) => value is not true;
}

public sealed class NonEmptyVisibilityConverter : IValueConverter
{
    public object Convert(object? value, Type targetType, object? parameter, CultureInfo culture) =>
        value is string { Length: > 0 } ? Visibility.Visible : Visibility.Collapsed;
    public object ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture) => Binding.DoNothing;
}

public sealed class InverseVisibilityConverter : IValueConverter
{
    public object Convert(object? value, Type targetType, object? parameter, CultureInfo culture) => value is true ? Visibility.Collapsed : Visibility.Visible;
    public object ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture) => Binding.DoNothing;
}
