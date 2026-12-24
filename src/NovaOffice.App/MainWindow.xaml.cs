using System.ComponentModel;
using System.Windows;
using NovaOffice.App.ViewModels;
using NovaOffice.Core.Modules;

namespace NovaOffice.App;

public partial class MainWindow : Window
{
    private bool _closeConfirmed;
    private bool _closing;

    public MainWindow(MainViewModel viewModel)
    {
        InitializeComponent();
        DataContext = viewModel;
        // El panel del asistente se construye la primera vez que se abre (arranque más rápido).
        viewModel.PropertyChanged += (_, e) =>
        {
            if (e.PropertyName == nameof(MainViewModel.IsAssistantOpen) && viewModel.IsAssistantOpen && AssistantHost.Content is null)
                AssistantHost.Content = new Assistant.AssistantPanel(viewModel.Assistant);
        };
        DragEnter += OnDragOver;
        DragOver += OnDragOver;
        DragLeave += (_, _) => ViewModel.IsDragOver = false;
        Drop += OnDrop;
    }

    private MainViewModel ViewModel => (MainViewModel)DataContext;

    private void OnDragOver(object sender, DragEventArgs e)
    {
        var accepted = e.Data.GetDataPresent(DataFormats.FileDrop)
                       && e.Data.GetData(DataFormats.FileDrop) is string[] files
                       && files.Any(f => KnownModules.FindByExtension(Path.GetExtension(f)) is not null);
        e.Effects = accepted ? DragDropEffects.Copy : DragDropEffects.None;
        ViewModel.IsDragOver = accepted;
        e.Handled = true;
    }

    private async void OnDrop(object sender, DragEventArgs e)
    {
        ViewModel.IsDragOver = false;
        if (e.Data.GetData(DataFormats.FileDrop) is not string[] files) return;
        foreach (var file in files) await ViewModel.OpenPathAsync(file);
    }

    protected override async void OnClosing(CancelEventArgs e)
    {
        if (_closeConfirmed)
        {
            base.OnClosing(e);
            return;
        }

        // Las preguntas de "¿Guardar cambios?" son asíncronas: se cancela este cierre
        // y se vuelve a cerrar cuando el usuario ha decidido.
        e.Cancel = true;
        if (_closing) return; // ya se está preguntando o guardando
        _closing = true;
        bool ready;
        try { ready = await ViewModel.PrepareToExitAsync(); }
        finally { _closing = false; }
        if (ready)
        {
            _closeConfirmed = true;
            // Si no hubo preguntas seguimos dentro de OnClosing: WPF no permite llamar a
            // Close() aquí, así que se aplaza hasta que termine el evento actual.
            _ = Dispatcher.BeginInvoke(Close);
        }
    }
}
