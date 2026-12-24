namespace NovaOffice.Core.Undo;

public interface IUndoableAction
{
    string Description { get; }
    void Undo();
    void Redo();
}

/// <summary>Acción definida con dos delegados.</summary>
public sealed class DelegateAction : IUndoableAction
{
    private readonly Action _undo;
    private readonly Action _redo;

    public DelegateAction(string description, Action redo, Action undo)
    {
        Description = description;
        _redo = redo;
        _undo = undo;
    }

    public string Description { get; }
    public void Undo() => _undo();
    public void Redo() => _redo();
}

/// <summary>Varias acciones que se deshacen y rehacen como una sola (por ejemplo "Reemplazar todo").</summary>
public sealed class CompositeAction : IUndoableAction
{
    private readonly List<IUndoableAction> _actions = new();

    public CompositeAction(string description) => Description = description;

    public string Description { get; }
    public int Count => _actions.Count;

    public void Add(IUndoableAction action) => _actions.Add(action);

    public void Undo()
    {
        for (var i = _actions.Count - 1; i >= 0; i--) _actions[i].Undo();
    }

    public void Redo()
    {
        foreach (var action in _actions) action.Redo();
    }
}

/// <summary>
/// Contrato mínimo de deshacer/rehacer que el shell usa con cualquier documento.
/// <see cref="UndoRedoManager"/> lo implementa; un módulo puede adaptarlo a la pila
/// nativa de su editor (por ejemplo, la del RichTextBox en NovaWriter).
/// </summary>
public interface IUndoRedo
{
    bool CanUndo { get; }
    bool CanRedo { get; }
    bool Undo();
    bool Redo();
    event EventHandler? Changed;
}

/// <summary>
/// Pila de deshacer/rehacer ilimitada (MaxDepth = 0) común a todos los módulos.
/// Los cambios propuestos por la IA también se registran aquí, así que siempre se pueden deshacer.
/// </summary>
public sealed class UndoRedoManager : IUndoRedo
{
    private readonly LinkedList<IUndoableAction> _undo = new();
    private readonly Stack<IUndoableAction> _redo = new();
    private readonly Stack<CompositeAction> _openTransactions = new();
    private bool _isApplying;

    /// <summary>0 = ilimitado.</summary>
    public int MaxDepth { get; set; }

    public bool CanUndo => _undo.Count > 0 && _openTransactions.Count == 0;
    public bool CanRedo => _redo.Count > 0 && _openTransactions.Count == 0;
    public string? UndoDescription => _undo.Last?.Value.Description;
    public string? RedoDescription => _redo.Count > 0 ? _redo.Peek().Description : null;
    public int UndoCount => _undo.Count;
    public int RedoCount => _redo.Count;

    public event EventHandler? Changed;

    /// <summary>Ejecuta la acción (Redo) y la registra.</summary>
    public void Execute(IUndoableAction action)
    {
        action.Redo();
        Push(action);
    }

    /// <summary>Registra una acción que ya se aplicó.</summary>
    public void Push(IUndoableAction action)
    {
        if (_isApplying) return;
        if (_openTransactions.Count > 0)
        {
            _openTransactions.Peek().Add(action);
            return;
        }

        _undo.AddLast(action);
        if (MaxDepth > 0)
            while (_undo.Count > MaxDepth) _undo.RemoveFirst();
        _redo.Clear();
        Changed?.Invoke(this, EventArgs.Empty);
    }

    public bool Undo()
    {
        if (!CanUndo) return false;
        var action = _undo.Last!.Value;
        // Primero se aplica: si falla, la acción sigue en la pila y no se pierde el historial.
        Apply(action.Undo);
        _undo.RemoveLast();
        _redo.Push(action);
        Changed?.Invoke(this, EventArgs.Empty);
        return true;
    }

    public bool Redo()
    {
        if (!CanRedo) return false;
        var action = _redo.Peek();
        Apply(action.Redo);
        _redo.Pop();
        _undo.AddLast(action);
        Changed?.Invoke(this, EventArgs.Empty);
        return true;
    }

    /// <summary>Agrupa las acciones registradas hasta Dispose en una sola entrada.</summary>
    public IDisposable BeginTransaction(string description)
    {
        var composite = new CompositeAction(description);
        _openTransactions.Push(composite);
        return new TransactionScope(this, composite);
    }

    public void Clear()
    {
        _undo.Clear();
        _redo.Clear();
        Changed?.Invoke(this, EventArgs.Empty);
    }

    private void Apply(Action action)
    {
        _isApplying = true;
        try { action(); }
        finally { _isApplying = false; }
    }

    private void EndTransaction(CompositeAction composite)
    {
        if (_openTransactions.Count == 0 || !ReferenceEquals(_openTransactions.Peek(), composite))
            throw new InvalidOperationException("Las transacciones de deshacer deben cerrarse en orden.");
        _openTransactions.Pop();
        if (composite.Count > 0) Push(composite);
        else Changed?.Invoke(this, EventArgs.Empty);
    }

    private sealed class TransactionScope : IDisposable
    {
        private readonly UndoRedoManager _owner;
        private readonly CompositeAction _composite;
        private bool _disposed;

        public TransactionScope(UndoRedoManager owner, CompositeAction composite)
        {
            _owner = owner;
            _composite = composite;
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            _owner.EndTransaction(_composite);
        }
    }
}
