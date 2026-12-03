using System.Collections.Generic;

namespace KanoAyuOffice.Core.Models;

public interface IUndoableCommand
{
    void Execute();
    void Undo();
}

public sealed class UndoManager
{
    private readonly LinkedList<IUndoableCommand> _undoStack = new();
    private readonly LinkedList<IUndoableCommand> _redoStack = new();

    public int MaxHistorySize { get; set; } = 100;

    public bool CanUndo => _undoStack.Count > 0;

    public bool CanRedo => _redoStack.Count > 0;

    public void Execute(IUndoableCommand command)
    {
        command.Execute();
        
        _undoStack.AddLast(command);
        _redoStack.Clear();

        if (_undoStack.Count > MaxHistorySize)
        {
            _undoStack.RemoveFirst();
        }
    }

    public void Undo()
    {
        if (!CanUndo || _undoStack.Last == null)
        {
            return;
        }

        var command = _undoStack.Last.Value;
        _undoStack.RemoveLast();
        
        command.Undo();
        
        _redoStack.AddLast(command);
    }

    public void Redo()
    {
        if (!CanRedo || _redoStack.Last == null)
        {
            return;
        }

        var command = _redoStack.Last.Value;
        _redoStack.RemoveLast();
        
        command.Execute();
        
        _undoStack.AddLast(command);
    }
}
