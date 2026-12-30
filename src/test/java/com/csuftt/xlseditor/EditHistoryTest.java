package com.csuftt.xlseditor;

import org.junit.jupiter.api.Test;

import static org.junit.jupiter.api.Assertions.*;

class EditHistoryTest {
    @Test
    void undoRedoTracksSavedStateAcrossBranches() {
        StringBuilder state = new StringBuilder();
        EditHistory history = new EditHistory();
        state.append("A");
        EditHistory.Change a = change(state, "", "A");
        history.push(a);
        assertTrue(history.isModified());
        history.undo();
        assertEquals("", state.toString());
        assertFalse(history.isModified());
        history.redo();
        assertEquals("A", state.toString());
        assertTrue(history.isModified());
        history.markSaved();
        assertFalse(history.isModified());
        history.undo();
        assertTrue(history.isModified());
        state.append("B");
        history.push(change(state, "", "B"));
        assertEquals("B", state.toString());
        assertTrue(history.isModified());
        assertFalse(history.canRedo());
        history.undo();
        assertEquals("", state.toString());
        assertTrue(history.isModified(), "saved state was superseded by a new branch");
        history.redo();
        assertEquals("B", state.toString());
        history.undo();
        assertEquals("", state.toString());
        assertFalse(history.canUndo());
        assertTrue(history.isModified(), "saved state was superseded and is unreachable");
    }

    private static EditHistory.Change change(StringBuilder state, String before, String after) {
        return new EditHistory.Change() {
            @Override public void undo() { state.setLength(0); state.append(before); }
            @Override public void redo() { state.setLength(0); state.append(after); }
        };
    }
}
