package com.csuftt.xlseditor;

import java.util.ArrayList;
import java.util.List;

/** Undo/redo command stack with an explicit saved-state marker. */
public final class EditHistory {
    public interface Change {
        void undo();
        void redo();
    }

    private final List<Change> changes = new ArrayList<>();
    private int cursor;
    private int savedCursor;

    public boolean canUndo() { return cursor > 0; }
    public boolean canRedo() { return cursor < changes.size(); }
    public boolean isModified() { return cursor != savedCursor; }

    public void push(Change change) {
        if (cursor < changes.size()) {
            changes.subList(cursor, changes.size()).clear();
        }
        if (savedCursor > cursor) {
            savedCursor = -1;
        }
        changes.add(change);
        cursor++;
    }

    public void undo() {
        if (!canUndo()) return;
        changes.get(cursor - 1).undo();
        cursor--;
    }

    public void redo() {
        if (!canRedo()) return;
        changes.get(cursor).redo();
        cursor++;
    }

    public void markSaved() {
        savedCursor = cursor;
    }

    public void clear() {
        changes.clear();
        cursor = 0;
        savedCursor = 0;
    }
}
