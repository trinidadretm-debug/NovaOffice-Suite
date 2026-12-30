using System.Diagnostics;
using System.Windows;
using Microsoft.Win32;
using NovaOffice.Core.Localization;

namespace NovaOffice.App.Services;

public enum SaveChoice { Save, DontSave, Cancel }

/// <summary>Diálogos del sistema envueltos para que los ViewModels no dependan de ventanas.</summary>
public sealed class DialogService
{
    private static Localizer L => Localizer.Instance;

    private static Window? Owner => Application.Current?.Windows.OfType<Window>().FirstOrDefault(w => w.IsActive)
                                    ?? Application.Current?.MainWindow;

    public void Info(string message) =>
        Show(message, MessageBoxButton.OK, MessageBoxImage.Information);

    public void Error(string message) =>
        Show(message, MessageBoxButton.OK, MessageBoxImage.Error);

    public bool Confirm(string message) =>
        Show(message, MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes;

    public SaveChoice AskSaveChanges(string documentName)
    {
        var result = Show(L.Format("Close_Prompt", documentName), MessageBoxButton.YesNoCancel, MessageBoxImage.Warning);
        return result switch
        {
            MessageBoxResult.Yes => SaveChoice.Save,
            MessageBoxResult.No => SaveChoice.DontSave,
            _ => SaveChoice.Cancel,
        };
    }

    /// <summary>Sí = guardar encima; No = guardar con otro nombre.</summary>
    public SaveChoice AskOverwriteWithLosses(string documentName, IReadOnlyList<string> losses) =>
        Show(L.Format("Loss_Confirm", documentName, "• " + string.Join("\n• ", losses)), MessageBoxButton.YesNoCancel, MessageBoxImage.Warning) switch
        {
            MessageBoxResult.Yes => SaveChoice.Save,
            MessageBoxResult.No => SaveChoice.DontSave,
            _ => SaveChoice.Cancel,
        };

    public string[] PickFilesToOpen(string filter, string initialFolder)
    {
        var dialog = new OpenFileDialog
        {
            Filter = filter,
            Multiselect = true,
            InitialDirectory = initialFolder,
            Title = L["Nav_Open"],
        };
        return dialog.ShowDialog(Owner) == true ? dialog.FileNames : Array.Empty<string>();
    }

    public string? PickSavePath(string filter, string initialFolder, string suggestedName)
    {
        var dialog = new SaveFileDialog
        {
            Filter = filter,
            InitialDirectory = initialFolder,
            FileName = suggestedName,
            AddExtension = true,
            OverwritePrompt = true,
            Title = L["Dialog_SaveAs"],
        };
        return dialog.ShowDialog(Owner) == true ? dialog.FileName : null;
    }

    /// <summary>Como <see cref="PickSavePath"/>, pero indica qué tipo (1 = el primero) eligió el usuario.</summary>
    public string? PickSavePath(string filter, string initialFolder, string suggestedName, out int filterIndex)
    {
        var dialog = new SaveFileDialog
        {
            Filter = filter,
            InitialDirectory = initialFolder,
            FileName = suggestedName,
            AddExtension = true,
            OverwritePrompt = true,
            Title = L["Dialog_SaveAs"],
        };
        var ok = dialog.ShowDialog(Owner) == true;
        filterIndex = dialog.FilterIndex;
        return ok ? dialog.FileName : null;
    }

    public Window? OwnerWindow => Owner;

    public string? PickFolder(string initialFolder)
    {
        var dialog = new OpenFolderDialog { InitialDirectory = initialFolder, Title = L["Settings_DefaultFolder"] };
        return dialog.ShowDialog(Owner) == true ? dialog.FolderName : null;
    }

    public void RevealInExplorer(string path)
    {
        var args = File.Exists(path) ? $"/select,\"{path}\"" : $"\"{path}\"";
        Process.Start(new ProcessStartInfo("explorer.exe", args) { UseShellExecute = true });
    }

    private static MessageBoxResult Show(string message, MessageBoxButton buttons, MessageBoxImage image)
    {
        var owner = Owner;
        return owner is null
            ? MessageBox.Show(message, L["App_Title"], buttons, image)
            : MessageBox.Show(owner, message, L["App_Title"], buttons, image);
    }
}
