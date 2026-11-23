using System.Runtime.ExceptionServices;

namespace NovaOffice.Writer.Tests;

/// <summary>Los objetos WPF (FlowDocument, RichTextBox) necesitan un hilo STA.</summary>
public static class Sta
{
    public static void Run(Action action)
    {
        ExceptionDispatchInfo? error = null;
        var thread = new Thread(() =>
        {
            try { action(); }
            catch (Exception ex) { error = ExceptionDispatchInfo.Capture(ex); }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();
        error?.Throw();
    }
}
