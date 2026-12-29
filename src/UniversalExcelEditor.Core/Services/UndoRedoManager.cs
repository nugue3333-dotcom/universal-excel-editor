using System;
using System.Collections.Generic;
using UniversalExcelEditor.Core.Models;

namespace UniversalExcelEditor.Core.Services;

public sealed record UndoSnapshot(string Description, int SheetIndex, SheetData SheetState);

public sealed class UndoRedoManager
{
    private readonly int _maxHistory;
    private readonly LinkedList<UndoSnapshot> _undoStack = new();
    private readonly Stack<UndoSnapshot> _redoStack = new();

    public UndoRedoManager(int maxHistory = 60)
    {
        _maxHistory = Math.Max(5, maxHistory);
    }

    public bool CanUndo => _undoStack.Count > 0;
    public bool CanRedo => _redoStack.Count > 0;
    public string? NextUndoDescription => _undoStack.Last?.Value.Description;
    public string? NextRedoDescription => _redoStack.Count > 0 ? _redoStack.Peek().Description : null;

    public void Clear()
    {
        _undoStack.Clear();
        _redoStack.Clear();
    }

    public void CaptureBeforeChange(WorkbookDocument doc, string description)
    {
        var snapshot = new UndoSnapshot(description, doc.ActiveSheetIndex, doc.ActiveSheet.Clone());
        _undoStack.AddLast(snapshot);
        while (_undoStack.Count > _maxHistory)
        {
            _undoStack.RemoveFirst();
        }
        _redoStack.Clear();
    }

    public bool Undo(WorkbookDocument doc)
    {
        if (_undoStack.Last is null) return false;
        var prev = _undoStack.Last.Value;
        _undoStack.RemoveLast();

        if (prev.SheetIndex < 0 || prev.SheetIndex >= doc.Sheets.Count)
        {
            return false;
        }

        var current = new UndoSnapshot(prev.Description, prev.SheetIndex, doc.Sheets[prev.SheetIndex].Clone());
        _redoStack.Push(current);

        doc.Sheets[prev.SheetIndex] = prev.SheetState.Clone();
        doc.ActiveSheetIndex = prev.SheetIndex;
        doc.IsDirty = true;
        return true;
    }

    public bool Redo(WorkbookDocument doc)
    {
        if (_redoStack.Count == 0) return false;
        var next = _redoStack.Pop();

        if (next.SheetIndex < 0 || next.SheetIndex >= doc.Sheets.Count)
        {
            return false;
        }

        var current = new UndoSnapshot(next.Description, next.SheetIndex, doc.Sheets[next.SheetIndex].Clone());
        _undoStack.AddLast(current);

        doc.Sheets[next.SheetIndex] = next.SheetState.Clone();
        doc.ActiveSheetIndex = next.SheetIndex;
        doc.IsDirty = true;
        return true;
    }
}
