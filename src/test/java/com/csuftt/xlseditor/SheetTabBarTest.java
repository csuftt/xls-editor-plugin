package com.csuftt.xlseditor;

import org.junit.jupiter.api.Test;

import javax.swing.*;
import java.awt.*;
import java.util.ArrayList;
import java.util.List;
import java.util.concurrent.Callable;
import java.util.concurrent.FutureTask;
import java.util.concurrent.atomic.AtomicBoolean;
import java.util.concurrent.atomic.AtomicInteger;

import static org.junit.jupiter.api.Assertions.*;

class SheetTabBarTest {
    private static <T> T edt(Callable<T> task) throws Exception {
        FutureTask<T> future = new FutureTask<>(task);
        SwingUtilities.invokeAndWait(future);
        return future.get();
    }

    private static List<JToggleButton> tabs(Container root) {
        List<JToggleButton> result = new ArrayList<>();
        collect(root, result);
        return result;
    }

    private static void collect(Container root, List<JToggleButton> out) {
        for (Component child : root.getComponents()) {
            if (child instanceof JToggleButton button) out.add(button);
            if (child instanceof Container container) collect(container, out);
        }
    }

    private static AbstractButton button(Container root, String text) {
        for (Component child : root.getComponents()) {
            if (child instanceof AbstractButton b && text.equals(b.getText())) return b;
            if (child instanceof Container container) {
                AbstractButton found = button(container, text);
                if (found != null) return found;
            }
        }
        return null;
    }

    private static JList<?> list(Container root) {
        for (Component child : root.getComponents()) {
            if (child instanceof JList<?> list) return list;
            if (child instanceof Container container) {
                JList<?> found = list(container);
                if (found != null) return found;
            }
        }
        return null;
    }

    private static void layoutTree(Component component) {
        if (component instanceof Container container) {
            container.doLayout();
            for (Component child : container.getComponents()) layoutTree(child);
        }
    }

    @Test void sheetBarStaysSingleLineTruncatesNamesAndChooserJumpsToAllSheets() throws Exception {
        edt(() -> {
            AtomicInteger selected = new AtomicInteger(-1);
            AtomicInteger deleted = new AtomicInteger(-1);
            AtomicBoolean created = new AtomicBoolean();
            SheetTabBar bar = new SheetTabBar(selected::set, () -> created.set(true), deleted::set);
            List<WorkbookService.SheetInfo> sheets = new ArrayList<>();
            for (int i = 0; i < 18; i++) {
                sheets.add(new WorkbookService.SheetInfo(i, "很长的Sheet名称_" + i + "_说明", i == 2, 1, 1, 0, 0));
            }
            bar.setSheets(sheets, 0, true);
            bar.setSize(560, 30);
            layoutTree(bar);

            List<JToggleButton> visible = tabs(bar).stream().filter(Component::isVisible).toList();
            assertFalse(visible.isEmpty());
            assertTrue(visible.size() < sheets.size(), "超出宽度应通过省略入口访问隐藏 Sheet");
            for (JToggleButton button : visible) {
                assertEquals(0, button.getY(), "Sheet 标签只能位于单行");
            }
            for (int i = 1; i < visible.size(); i++) {
                assertTrue(visible.get(i).getX() >= visible.get(i - 1).getX() + visible.get(i - 1).getWidth(),
                        "Sheet 标签不能重叠");
            }
            assertTrue(visible.stream().anyMatch(button -> button.getText().endsWith("...")),
                    "长名称应截断并追加省略号");
            assertTrue(visible.stream().anyMatch(button -> button.getToolTipText().contains("很长的Sheet名称")),
                    "截断标签应保留完整名称提示");
            assertNotNull(button(bar, "…"));
            AbstractButton add = button(bar, "+");
            assertNotNull(add);
            assertTrue(add.isEnabled());

            JPopupMenu chooser = bar.chooserForTest();
            assertEquals(18, bar.chooserTitlesForTest().size());
            assertTrue(bar.chooserTitlesForTest().get(2).contains("隐藏"));
            JList<?> list = bar.chooserListForTest();
            assertEquals(18, list.getModel().getSize());
            bar.chooseForTest(17);
            assertEquals(17, selected.get());
            bar.setSelectedIndex(17);
            layoutTree(bar);
            assertTrue(tabs(bar).stream().filter(Component::isVisible)
                    .anyMatch(button -> button.isSelected()
                            && button.getToolTipText().contains("很长的Sheet名称_17_说明")));
            add.doClick(0);
            assertTrue(created.get());
            bar.chooseForTest(17);
            AbstractButton chooserNew = button(chooser, "新建工作表");
            AbstractButton chooserDelete = button(chooser, "删除当前工作表");
            assertNotNull(chooserNew);
            assertNotNull(chooserDelete);
            assertTrue(chooserDelete.isEnabled());
            chooserDelete.doClick(0);
            assertEquals(17, deleted.get());
            bar.setEditable(false);
            assertFalse(add.isEnabled());
            assertFalse(chooserNew.isEnabled());
            assertFalse(chooserDelete.isEnabled());
            return null;
        });
    }
}
