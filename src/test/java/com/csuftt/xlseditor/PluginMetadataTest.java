package com.csuftt.xlseditor;

import com.intellij.openapi.fileEditor.FileEditor;
import com.intellij.openapi.fileEditor.FileEditorPolicy;
import com.intellij.openapi.project.DumbAware;
import com.intellij.testFramework.LightVirtualFile;
import org.junit.jupiter.api.Test;

import javax.swing.SwingUtilities;
import java.io.InputStream;
import java.nio.charset.StandardCharsets;

import static org.junit.jupiter.api.Assertions.*;

class PluginMetadataTest {
    @Test
    void fileTypeBeanNameMatchesImplementationAndProviderIsDumbAware() throws Exception {
        try (InputStream input = getClass().getResourceAsStream("/META-INF/plugin.xml")) {
            assertNotNull(input, "plugin.xml must be on the test classpath");
            String xml = new String(input.readAllBytes(), StandardCharsets.UTF_8);
            assertTrue(xml.contains("<fileType name=\"XLS_WORKBOOK\""),
                    "fileType name must match XlsFileType.getName()");
            assertTrue(xml.contains("extensions=\"xls;xlsx\""));
            assertEquals("XLS_WORKBOOK", XlsFileType.INSTANCE.getName());
        }
        assertTrue(DumbAware.class.isAssignableFrom(XlsFileEditorProvider.class));
    }

    @Test
    void workbookDoesNotOpenAnAdditionalDataEditor() {
        assertEquals(FileEditorPolicy.HIDE_OTHER_EDITORS, new XlsFileEditorProvider().getPolicy());
    }

    @Test
    void fileEditorReturnsTheOriginalFileEvenWhenOpeningFails() throws Exception {
        assertEquals(XlsFileEditor.class, XlsFileEditor.class.getMethod("getFile").getDeclaringClass());
        SwingUtilities.invokeAndWait(() -> {
            var file = new LightVirtualFile("工作簿.xlsx");
            FileEditor editor = new XlsFileEditor(file);
            try {
                assertSame(file, editor.getFile());
            } finally {
                editor.dispose();
            }
            assertFalse(editor.isValid());
            assertSame(file, editor.getFile());
        });
    }
}
