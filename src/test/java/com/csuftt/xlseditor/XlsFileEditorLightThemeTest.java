package com.csuftt.xlseditor;

import com.intellij.openapi.fileEditor.FileEditor;
import com.intellij.testFramework.LightVirtualFile;
import org.junit.jupiter.api.Test;

import javax.swing.JComponent;
import javax.swing.JLabel;
import javax.swing.JScrollPane;
import javax.swing.JTabbedPane;
import javax.swing.JTextArea;
import javax.swing.SwingConstants;
import javax.swing.SwingUtilities;
import javax.swing.UIManager;
import java.awt.Color;
import java.awt.Component;
import java.awt.Container;
import java.util.ArrayList;
import java.util.List;

import static org.junit.jupiter.api.Assertions.*;

class XlsFileEditorLightThemeTest {
    @Test
    void editorChromeStaysLightAndCompactWhenIdeThemeIsDark() throws Exception {
        String[] keys = {
                "Panel.background", "Button.background", "Button.foreground",
                "TextArea.background", "TextArea.foreground",
                "TabbedPane.background", "TabbedPane.foreground",
                "TableHeader.background", "TableHeader.foreground"
        };
        Object[] previous = new Object[keys.length];
        for (int i = 0; i < keys.length; i++) {
            previous[i] = UIManager.get(keys[i]);
            UIManager.put(keys[i], new Color(32, 34, 38));
        }
        try {
            SwingUtilities.invokeAndWait(() -> {
                FileEditor editor = new XlsFileEditor(new LightVirtualFile("工作簿.xlsx"));
                try {
                    JComponent root = editor.getComponent();
                    List<JComponent> components = new ArrayList<>();
                    collect(root, components);
                    for (JComponent component : components) {
                        if (component.isOpaque() && component.getBackground() != null) {
                            assertTrue(brightness(component.getBackground()) >= 200,
                                    component.getClass().getSimpleName() + " background must stay light");
                        }
                        if (component instanceof JLabel label && label.getForeground() != null) {
                            assertTrue(brightness(label.getForeground()) <= 160,
                                    "label text must stay dark on the light workspace");
                        }
                    }
                    JTextArea formula = components.stream()
                            .filter(JTextArea.class::isInstance).map(JTextArea.class::cast)
                            .findFirst().orElseThrow();
                    assertEquals(1, formula.getRows());
                    assertFalse(formula.getLineWrap());
                    assertNull(components.stream().filter(c -> c instanceof JLabel label
                            && "fx".equals(label.getText())).findFirst().orElse(null));
                    assertNull(components.stream().filter(c -> c instanceof javax.swing.AbstractButton button
                            && "展开".equals(button.getText())).findFirst().orElse(null));
                    javax.swing.AbstractButton fullscreen = components.stream()
                            .filter(javax.swing.AbstractButton.class::isInstance)
                            .map(javax.swing.AbstractButton.class::cast)
                            .filter(button -> "fullscreen".equals(button.getClientProperty("xls.role")))
                            .findFirst().orElseThrow();
                    assertEquals("", fullscreen.getText());
                    assertNotNull(fullscreen.getIcon());
                    assertEquals("全屏", fullscreen.getClientProperty("accessibleName"));
                    var formulaPanel = SwingUtilities.getAncestorOfClass(JScrollPane.class, formula).getParent();
                    assertSame(fullscreen, ((java.awt.BorderLayout) formulaPanel.getLayout())
                            .getLayoutComponent(java.awt.BorderLayout.EAST));
                    JScrollPane formulaScroll = (JScrollPane) SwingUtilities.getAncestorOfClass(
                            JScrollPane.class, formula);
                    assertNotNull(formulaScroll);
                    assertTrue(formulaScroll.getPreferredSize().height <= 30,
                            "formula bar must stay a single compact row");
                    JTabbedPane tabs = components.stream()
                            .filter(JTabbedPane.class::isInstance).map(JTabbedPane.class::cast)
                            .findFirst().orElseThrow();
                    assertEquals(SwingConstants.BOTTOM, tabs.getTabPlacement(),
                            "sheet tabs must be at the bottom");
                } finally {
                    editor.dispose();
                }
            });
        } finally {
            for (int i = 0; i < keys.length; i++) UIManager.put(keys[i], previous[i]);
        }
    }

    private static void collect(Component component, List<JComponent> result) {
        if (component instanceof JComponent jComponent) result.add(jComponent);
        if (component instanceof Container container) {
            for (Component child : container.getComponents()) collect(child, result);
        }
    }

    private static int brightness(Color color) {
        return (color.getRed() * 299 + color.getGreen() * 587 + color.getBlue() * 114) / 1000;
    }
}
