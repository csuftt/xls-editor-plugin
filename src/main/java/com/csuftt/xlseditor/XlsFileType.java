package com.csuftt.xlseditor;

import com.intellij.openapi.fileTypes.FileType;
import com.intellij.openapi.util.NlsContexts;
import org.jetbrains.annotations.NotNull;
import org.jetbrains.annotations.Nullable;

import javax.swing.Icon;

public final class XlsFileType implements FileType {
    public static final XlsFileType INSTANCE = new XlsFileType();
    private XlsFileType() { }

    @Override public @NotNull String getName() { return "XLS_WORKBOOK"; }
    @Override public @NotNull @NlsContexts.Label String getDescription() { return "Microsoft Excel workbook"; }
    @Override public @NotNull String getDefaultExtension() { return "xlsx"; }
    @Override public @Nullable Icon getIcon() { return null; }
    @Override public boolean isBinary() { return true; }
    @Override public boolean isReadOnly() { return false; }
}
