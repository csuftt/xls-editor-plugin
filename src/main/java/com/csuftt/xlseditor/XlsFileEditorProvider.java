package com.csuftt.xlseditor;

import com.intellij.openapi.fileEditor.FileEditor;
import com.intellij.openapi.fileEditor.FileEditorManager;
import com.intellij.openapi.fileEditor.FileEditorPolicy;
import com.intellij.openapi.fileEditor.FileEditorProvider;
import com.intellij.openapi.project.DumbAware;
import com.intellij.openapi.project.Project;
import com.intellij.openapi.vfs.VirtualFile;
import org.jetbrains.annotations.NotNull;

public final class XlsFileEditorProvider implements FileEditorProvider, DumbAware {
    @Override public boolean accept(@NotNull Project project, @NotNull VirtualFile file) {
        if (!file.isInLocalFileSystem() || file.isDirectory()) return false;
        String extension = file.getExtension();
        return "xls".equalsIgnoreCase(extension) || "xlsx".equalsIgnoreCase(extension);
    }

    @Override public @NotNull FileEditor createEditor(@NotNull Project project, @NotNull VirtualFile file) {
        return new XlsFileEditor(file, FullscreenController.defaultFactory(), () -> {
            if (project.isDisposed() || !file.isValid()) return;
            FileEditorManager manager = FileEditorManager.getInstance(project);
            if (manager.isFileOpen(file)) manager.openFile(file, true);
        });
    }

    @Override public void disposeEditor(@NotNull FileEditor editor) { editor.dispose(); }
    @Override public @NotNull String getEditorTypeId() { return "com.csuftt.xlseditor.editor"; }
    @Override public @NotNull FileEditorPolicy getPolicy() { return FileEditorPolicy.HIDE_OTHER_EDITORS; }
}
