package com.csuftt.xlseditor;

import com.intellij.testFramework.LightVirtualFile;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import javax.swing.*;
import java.awt.*;
import java.awt.image.BufferedImage;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.concurrent.Callable;
import java.util.concurrent.FutureTask;

import static org.junit.jupiter.api.Assertions.*;

class EditorWorkflowTest {
    @TempDir Path dir;

    private Path sample(boolean formula) throws Exception {
        Path file = dir.resolve("test.xlsx");
        try (var wb = new XSSFWorkbook(); var out = Files.newOutputStream(file)) {
            var first = wb.createSheet("说明");
            first.createRow(12).createCell(1).setCellValue("第二段");
            first.createRow(13).createCell(1).setCellValue("第一段");
            if (formula) first.createRow(14).createCell(1).setCellFormula("B14 & B13");
            wb.createSheet("汇总").createRow(0).createCell(0).setCellValue("另一页");
            wb.write(out);
        }
        return file;
    }

    private static LightVirtualFile localFile(Path file) {
        return new LightVirtualFile(file.getFileName().toString()) {
            @Override public boolean isInLocalFileSystem() { return true; }
            @Override public String getPath() { return file.toString(); }
        };
    }

    private static XlsFileEditor open(Path file) {
        return new XlsFileEditor(localFile(file));
    }

    private static <T> T find(Component root, Class<T> type) {
        if (type.isInstance(root)) return type.cast(root);
        if (root instanceof Container parent) {
            for (Component child : parent.getComponents()) {
                T hit = find(child, type);
                if (hit != null) return hit;
            }
        }
        return null;
    }

    private static JMenuItem popupDeleteItem(Container root) {
        for (Component child : root.getComponents()) {
            if (child instanceof JMenuItem item && item.getText() != null
                    && item.getText().startsWith("删除")) {
                return item;
            }
            if (child instanceof Container container) {
                JMenuItem hit = popupDeleteItem(container);
                if (hit != null) return hit;
            }
        }
        return null;
    }

    private static <T> T edt(Callable<T> task) throws Exception {
        var future = new FutureTask<>(task);
        SwingUtilities.invokeAndWait(future);
        return future.get();
    }

    @Test void switchCellAndSheetCommitsToPreviousAddress() throws Exception {
        Path file = sample(true);
        edt(() -> {
            var editor = open(file);
            try {
                var table = (MergedCellTable) editor.getPreferredFocusedComponent();
                var bar = find(editor.getComponent(), JTextArea.class);
                var tabs = find(editor.getComponent(), JTabbedPane.class);
                table.changeSelection(13, 1, false, false);
                assertEquals("第一段", bar.getText());
                bar.setText("新内容");
                table.changeSelection(14, 0, false, false);
                assertEquals("新内容", table.sheetModel().cell(13, 1).displayText());
                assertEquals("", bar.getText());
                assertTrue(editor.isModified());
                table.changeSelection(14, 1, false, false);
                assertEquals("=B14 & B13", bar.getText());
                assertEquals("新内容第二段", table.sheetModel().cell(14, 1).displayText());
                bar.setText("=B13&B14");
                tabs.setSelectedIndex(1);
                assertEquals("第二段新内容", table.sheetModel().cell(14, 1).displayText());
                tabs.setSelectedIndex(0);
                assertEquals("=B13&B14", bar.getText());
                table.getActionMap().get("xlsUndo").actionPerformed(null);
                assertEquals("=B14 & B13", bar.getText());
                bar.setText("取消");
                bar.getActionMap().get("revertFormulaBar").actionPerformed(null);
                assertEquals("=B14 & B13", bar.getText());
                table.getActionMap().get("xlsUndo").actionPerformed(null);
                assertFalse(editor.isModified());
            } finally { editor.dispose(); }
            return null;
        });
    }

    private static void await(Callable<Boolean> ready) throws Exception {
        long end = System.nanoTime() + 10_000_000_000L;
        while (!edt(ready)) {
            if (System.nanoTime() > end) fail("等待后台文件操作超时");
            Thread.sleep(25);
        }
    }

    private static MergedCellTable current(XlsFileEditor editor) {
        return (MergedCellTable) editor.getPreferredFocusedComponent();
    }

    @Test void activationRefreshesExternalFormulaButKeepsDraft() throws Exception {
        Path file = sample(false);
        var editor = edt(() -> open(file));
        try {
            sample(true);
            edt(() -> { editor.selectNotify(); return null; });
            await(() -> current(editor).sheetModel().cell(14, 1).kind() == CellValue.Kind.FORMULA);
            var bar = edt(() -> {
                current(editor).changeSelection(14, 1, false, false);
                var input = find(editor.getComponent(), JTextArea.class);
                assertEquals("=B14 & B13", input.getText());
                input.setText("=B13&B14");
                return input;
            });
            sample(false);
            edt(() -> { editor.selectNotify(); return null; });
            await(() -> {
                ListLabels labels = new ListLabels();
                labels.collect(editor.getComponent());
                return labels.stream().anyMatch(s -> s.contains("已保留本地编辑"));
            });
            assertEquals("=B13&B14", edt(bar::getText));
            assertTrue(edt(editor::isModified));
        } finally { edt(() -> { editor.dispose(); return null; }); }
    }

    private static class ListLabels extends java.util.ArrayList<String> {
        void collect(Component component) {
            if (component instanceof JLabel label && label.getText() != null) add(label.getText());
            if (component instanceof Container parent) for (var child : parent.getComponents()) collect(child);
        }
    }

    @Test void invalidInputKeepsDraftAndEscapeCancelsIt() throws Exception {
        Path file = sample(true);
        var editor = edt(() -> open(file));
        try {
            edt(() -> {
                current(editor).changeSelection(13, 1, false, false);
                find(editor.getComponent(), JTextArea.class).setText("=SUM(");
                current(editor).changeSelection(12, 0, false, false);
                return null;
            });
            edt(() -> {
                var bar = find(editor.getComponent(), JTextArea.class);
                assertEquals("=SUM(", bar.getText());
                assertEquals(13, current(editor).getSelectedRow());
                assertEquals(1, current(editor).getSelectedColumn());
                assertEquals("第一段", current(editor).sheetModel().cell(13, 1).displayText());
                bar.getActionMap().get("revertFormulaBar").actionPerformed(null);
                assertFalse(editor.isModified());
                assertEquals("第一段", bar.getText());
                return null;
            });
        } finally { edt(() -> { editor.dispose(); return null; }); }
    }

    @Test void saveActionCommitsDraftInBlankAreaAndReopens() throws Exception {
        Path file = sample(false);
        var editor = edt(() -> open(file));
        try {
            edt(() -> {
                current(editor).changeSelection(14, 1, false, false);
                var bar = find(editor.getComponent(), JTextArea.class);
                bar.setText("=B14 & B13");
                assertTrue(editor.isModified());
                bar.getActionMap().get("xlsSave").actionPerformed(null);
                return null;
            });
            await(() -> !editor.isModified());
            try (var reopened = WorkbookService.open(file)) {
                assertEquals("第一段第二段", reopened.readCell(0, 14, 1).displayText());
                assertEquals("=B14 & B13", reopened.readCell(0, 14, 1).editText());
            }
        } finally { edt(() -> { editor.dispose(); return null; }); }
    }

    private static AbstractButton findByRole(Component root, String role) {
        if (root instanceof javax.swing.JComponent jc
                && role.equals(jc.getClientProperty("xls.role"))
                && root instanceof AbstractButton button) return button;
        if (root instanceof Container parent) {
            for (Component child : parent.getComponents()) {
                AbstractButton found = findByRole(child, role);
                if (found != null) return found;
            }
        }
        return null;
    }

    @Test void longCellPreviewAndExpandedFormulaBarKeepOriginalText() throws Exception {
        Path file = sample(true);
        edt(() -> {
            var editor = open(file);
            try {
                var table = current(editor);
                var bar = find(editor.getComponent(), JTextArea.class);
                String longText = "中文long/path/".repeat(400) + "\n第二段";
                table.changeSelection(13, 1, false, false);
                assertEquals(26, editor.formulaHeightForTest());
                bar.setText(longText);
                flushFormulaHeight(editor);
                int tall = editor.formulaHeightForTest();
                assertTrue(tall > 26);
                assertEquals(editor.formulaMaximumHeightForTest(), tall);
                assertTrue(editor.formulaScrollForTest().getVerticalScrollBarPolicy()
                        == ScrollPaneConstants.VERTICAL_SCROLLBAR_AS_NEEDED);
                assertFalse(bar.getLineWrap(), "公式栏保持单行输入语义，Shift+Enter 可主动换行");
                assertFalse(bar.getText().contains("fx"));
                assertNull(buttonWithText(editor.getComponent(), "展开"));
                AbstractButton button = findByRole(editor.getComponent(), "fullscreen");
                assertNotNull(button);
                assertEquals("", button.getText());
                assertNotNull(button.getIcon());
                var panel = SwingUtilities.getAncestorOfClass(JScrollPane.class, bar).getParent();
                assertSame(button, ((BorderLayout) panel.getLayout()).getLayoutComponent(BorderLayout.EAST));
                assertEquals("全屏", button.getClientProperty("accessibleName"));
                bar.setText("短内容");
                flushFormulaHeight(editor);
                assertEquals(26, editor.formulaHeightForTest());
                assertEquals("第一段", table.sheetModel().cell(13, 1).editText(),
                        "尚未提交的公式栏草稿不会直接写入模型");
                bar.setText(longText);
                bar.getActionMap().get("commitFormulaBar").actionPerformed(null);
                assertEquals(longText, table.sheetModel().cell(13, 1).editText());
            } finally { editor.dispose(); }
            return null;
        });
    }

    private static void flushFormulaHeight(XlsFileEditor editor) throws Exception {
        if (SwingUtilities.isEventDispatchThread()) {
            var loop = java.awt.Toolkit.getDefaultToolkit().getSystemEventQueue().createSecondaryLoop();
            SwingUtilities.invokeLater(loop::exit);
            loop.enter();
        } else {
            FutureTask<Void> flush = new FutureTask<>(() -> null);
            javax.swing.SwingUtilities.invokeLater(flush);
            flush.get();
        }
        assertTrue(editor.formulaHeightForTest() <= editor.formulaMaximumHeightForTest());
    }


    @Test void menuInsertsAndDeletesWithUndoAndRedo() throws Exception {
        Path file = sample(true);
        edt(() -> {
            var editor = open(file);
            try {
                var table = current(editor);
                var bar = find(editor.getComponent(), JTextArea.class);
                table.changeSelection(13, 1, false, false);
                bar.setText("新值");
                var menu = (SheetPopupMenu) table.getComponentPopupMenu();
                var cell = table.getCellRect(13, 1, false);
                assertTrue(menu.prepare(table, new Point(cell.x + 2, cell.y + 2)));
                ((JMenuItem) menu.getComponent(0)).doClick(0);
                assertEquals("新值", current(editor).sheetModel().cell(14, 1).displayText());
                assertEquals("新值第二段", current(editor).sheetModel().cell(15, 1).displayText());
                current(editor).getActionMap().get("xlsUndo").actionPerformed(null);
                assertEquals("新值", current(editor).sheetModel().cell(13, 1).displayText());
                current(editor).getActionMap().get("xlsRedo").actionPerformed(null);
                table = current(editor);
                menu = (SheetPopupMenu) table.getTableHeader().getComponentPopupMenu();
                assertTrue(menu.prepare(table.getTableHeader(), new Point(5, 5)));
                var delete = popupDeleteItem(menu);
                assertNotNull(delete);
                delete.doClick(0);
                assertEquals("新值第二段", current(editor).sheetModel().cell(15, 0).displayText());
                current(editor).getActionMap().get("xlsUndo").actionPerformed(null);
                assertEquals("新值第二段", current(editor).sheetModel().cell(15, 1).displayText());
            } finally { editor.dispose(); }
            return null;
        });
    }

    @Test void copiedWorkbookSavesNewInputAndPreservesFormulaAndStyles() throws Exception {
        String path = System.getenv("XLS_EDITOR_B15_COPY");
        Path original = path == null ? sample(true) : Path.of(path);
        Path copy = Files.copy(original, dir.resolve("round-trip.xlsx"));
        var editor = edt(() -> open(copy));
        try {
            edt(() -> {
                var table = current(editor);
                table.changeSelection(13, 1, false, false);
                var bar = find(editor.getComponent(), JTextArea.class);
                bar.setText("测试更改");
                table.changeSelection(14, 1, false, false);
                assertEquals("=B14 & B13", bar.getText());
                assertTrue(table.sheetModel().cell(14, 1).displayText().startsWith("测试更改"));
                table.getActionMap().get("xlsSave").actionPerformed(null);
                return null;
            });
            await(() -> !editor.isModified());
        } finally { edt(() -> { editor.dispose(); return null; }); }
        try (var source = WorkbookService.open(original); var result = WorkbookService.open(copy)) {
            assertEquals(source.sheets(), result.sheets());
            assertEquals("测试更改", result.readCell(0, 13, 1).editText());
            assertEquals("=B14 & B13", result.readCell(0, 14, 1).editText());
            assertTrue(result.readCell(0, 14, 1).displayText().equals("测试更改" + source.readCell(0, 12, 1).displayText()));
            for (var info : source.sheets()) {
                int sheet = info.index();
                assertEquals(source.mergedRanges(sheet), result.mergedRanges(sheet));
                for (int c = 0; c < info.columns(); c++) {
                    assertEquals(source.columnWidthPx(sheet, c), result.columnWidthPx(sheet, c));
                    for (int r = 0; r < info.rows(); r++) {
                        if (c == 0) assertEquals(source.rowHeightPx(sheet, r), result.rowHeightPx(sheet, r));
                        assertEquals(source.styleAt(sheet, r, c), result.styleAt(sheet, r, c));
                        if (!(sheet == 0 && r == 13 && c == 1)) {
                            assertTrue(source.readCell(sheet, r, c).editText().equals(result.readCell(sheet, r, c).editText()),
                                    "非目标单元格发生变化");
                        }
                    }
                }
            }
        }
    }

    private static AbstractButton findFullscreenButton(Component root) {
        if (root instanceof javax.swing.JComponent component
                && "fullscreen".equals(component.getClientProperty("xls.role"))
                && root instanceof AbstractButton button) return button;
        if (root instanceof Container container) {
            for (Component child : container.getComponents()) {
                AbstractButton found = findFullscreenButton(child);
                if (found != null) return found;
            }
        }
        return null;
    }

    private static AbstractButton buttonWithText(Component root, String text) {
        if (root instanceof AbstractButton button && text.equals(button.getText())) return button;
        if (root instanceof Container parent) {
            for (Component child : parent.getComponents()) {
                AbstractButton found = buttonWithText(child, text);
                if (found != null) return found;
            }
        }
        return null;
    }

    private static final class TestWindow implements FullscreenController.Surface {
        final JPanel panel = new JPanel(new BorderLayout());
        Runnable close;
        int returns;
        int disposals;

        XlsFileEditor openEditor(Path file) {
            return new XlsFileEditor(localFile(file), (config, title, requestExit) -> {
                close = requestExit;
                return this;
            }, () -> returns++);
        }

        @Override public Container container() { return panel; }
        @Override public void showWindow() {
            panel.setSize(1200, 800);
            panel.doLayout();
            // 模拟新窗口布局重置了视口，验证下一次 EDT 事件能恢复首屏位置。
            JTabbedPane tabs = find(panel, JTabbedPane.class);
            ((JScrollPane) tabs.getSelectedComponent()).getViewport().setViewPosition(new Point());
        }
        @Override public void dispose() { disposals++; }
    }

    private static void escape(JComponent source) {
        var key = KeyStroke.getKeyStroke(java.awt.event.KeyEvent.VK_ESCAPE, 0);
        Object binding = source.getInputMap(JComponent.WHEN_FOCUSED).get(key);
        Action action = source.getActionMap().get(binding);
        assertNotNull(action);
        assertTrue(action.isEnabled());
        action.actionPerformed(null);
    }

    @Test void fullscreenKeepsViewportSelectionWorkbookAndHistory() throws Exception {
        Path file = sample(true);
        byte[] before = Files.readAllBytes(file);
        TestWindow window = new TestWindow();
        var editor = edt(() -> window.openEditor(file));
        try {
            var host = edt(editor::getComponent);
            Point position = new Point(43, 105);
            var table = edt(() -> {
                var tabs = find(host, JTabbedPane.class);
                tabs.setSelectedIndex(1);
                var tableBefore = current(editor);
                var scroll = (JScrollPane) tabs.getSelectedComponent();
                scroll.setSize(520, 340);
                scroll.doLayout();
                tableBefore.setSize(tableBefore.getPreferredSize());
                tableBefore.setRowSelectionInterval(8, 10);
                tableBefore.setColumnSelectionInterval(1, 2);
                scroll.getViewport().setViewPosition(position);
                find(host, JTextArea.class).setText("切换前的草稿");
                findFullscreenButton(host).doClick(0);
                assertSame(host, editor.getComponent());
                assertNotNull(buttonWithText(host, "返回编辑器"));
                assertNull(find(host, JTabbedPane.class));
                assertSame(tabs, find(window.panel, JTabbedPane.class));
                assertEquals(1, tabs.getSelectedIndex());
                assertTrue(editor.isModified());
                return tableBefore;
            });
            edt(() -> {
                assertEquals(position, ((JViewport) table.getParent()).getViewPosition());
                assertArrayEquals(new int[]{8, 9, 10}, table.getSelectedRows());
                assertArrayEquals(new int[]{1, 2}, table.getSelectedColumns());
                assertEquals("切换前的草稿", table.sheetModel().cell(8, 1).editText());
                table.changeSelection(11, 2, false, false);
                assertTrue(table.editCellAt(11, 2));
                ((JTextField) table.getEditorComponent()).setText("全屏内输入");
                findFullscreenButton(window.panel).doClick(0);
                assertSame(table, current(editor));
                assertEquals(1, window.returns);
                assertEquals(1, window.disposals);
                assertEquals("全屏内输入", table.sheetModel().cell(11, 2).editText());
                buttonWithText(host, "撤销").doClick(0);
                assertEquals("", table.sheetModel().cell(11, 2).editText());
                buttonWithText(host, "撤销").doClick(0);
                assertFalse(editor.isModified());
                buttonWithText(host, "重做").doClick(0);
                table.selectAxis(false, 4, 2);
                findFullscreenButton(host).doClick(0);
                assertEquals(new MergedCellTable.AxisSelection(false, 4, 2), table.axisSelection());
                window.close.run();
                assertSame(table, current(editor));
                assertEquals(2, window.returns);
                assertEquals(new MergedCellTable.AxisSelection(false, 4, 2), table.axisSelection());
                return null;
            });
            assertArrayEquals(before, Files.readAllBytes(file), "切换窗口不应自动保存");
            edt(() -> {
                findFullscreenButton(host).doClick(0);
                buttonWithText(window.panel, "保存").doClick(0);
                return null;
            });
            await(() -> !editor.isModified());
            try (var saved = WorkbookService.open(file)) {
                assertEquals("切换前的草稿", saved.readCell(1, 8, 1).editText());
            }
        } finally {
            edt(() -> { editor.dispose(); return null; });
        }
        assertEquals(3, window.disposals);
        assertEquals(2, window.returns, "关闭编辑器不能重新打开文件");
    }

    @Test void fullscreenEscapeCancelsInputFirstAndInvalidEditsSurviveCloseRequests() throws Exception {
        Path file = sample(false);
        edt(() -> {
            TestWindow window = new TestWindow();
            var editor = window.openEditor(file);
            try {
                var table = current(editor);
                var bar = find(editor.getComponent(), JTextArea.class);
                table.changeSelection(13, 1, false, false);
                findFullscreenButton(editor.getComponent()).doClick(0);
                bar.setText("=SUM(");
                window.close.run();
                assertEquals(0, window.disposals);
                assertEquals("=SUM(", bar.getText());
                escape(bar);
                assertEquals("第一段", bar.getText());
                assertFalse(editor.isModified());
                assertTrue(table.editCellAt(13, 1));
                ((JTextField) table.getEditorComponent()).setText("=SUM(");
                window.close.run();
                assertTrue(table.isEditing());
                assertEquals("=SUM(", table.getCellEditor().getCellEditorValue());
                escape(table);
                assertFalse(table.isEditing());
                assertEquals(0, window.disposals);
                escape(table);
                assertEquals(1, window.disposals);
                assertSame(table, current(editor));
                assertFalse(editor.isModified());
            } finally { editor.dispose(); }
            return null;
        });
    }

    @Test void wrapTextToolbarTogglesSelectionUndoRedoAndRoundTrips() throws Exception {
        Path file = dir.resolve("wrap-toolbar.xlsx");
        try (var wb = new XSSFWorkbook(); var out = Files.newOutputStream(file)) {
            var sheet = wb.createSheet("换行");
            var wrapped = wb.createCellStyle();
            wrapped.setWrapText(true);
            sheet.createRow(0).createCell(0).setCellValue("A");
            sheet.getRow(0).createCell(1).setCellValue("B");
            sheet.getRow(0).getCell(1).setCellStyle(wrapped);
            sheet.createRow(1).createCell(0).setCellValue("C");
            sheet.createRow(1).createCell(1).setCellValue("D");
            wb.write(out);
        }
        var editor = edt(() -> open(file));
        try {
            edt(() -> {
                AbstractButton wrapButton = buttonWithText(editor.getComponent(), "自动换行");
                assertNotNull(wrapButton, "应提供自动换行按钮");
                assertNull(buttonWithText(editor.getComponent(), "列宽自适应"),
                        "列宽自适应工具栏按钮应移除");
                assertNull(buttonWithText(editor.getComponent(), "行高自适应"),
                        "行高自适应工具栏按钮应移除");
                assertTrue(wrapButton.isEnabled());
                var table = current(editor);
                table.setRowSelectionInterval(0, 1);
                table.setColumnSelectionInterval(0, 1);
                assertFalse(wrapButton.isSelected(), "混合选区不应显示为全量换行开启");
                wrapButton.doClick(0);
                for (int r = 0; r <= 1; r++) {
                    for (int c = 0; c <= 1; c++) {
                        assertTrue(table.sheetModel().styleAt(r, c).wrapText());
                    }
                }
                assertTrue(editor.isModified());
                assertTrue(wrapButton.isSelected());
                table.getActionMap().get("xlsUndo").actionPerformed(null);
                assertFalse(table.sheetModel().styleAt(0, 0).wrapText());
                assertTrue(table.sheetModel().styleAt(0, 1).wrapText(),
                        "撤销应恢复混合选区原有状态");
                assertFalse(editor.isModified());
                table.getActionMap().get("xlsRedo").actionPerformed(null);
                assertTrue(table.sheetModel().styleAt(0, 0).wrapText());
                assertTrue(table.sheetModel().styleAt(1, 1).wrapText());
                assertTrue(editor.isModified());
                wrapButton.doClick(0);
                for (int r = 0; r <= 1; r++) {
                    for (int c = 0; c <= 1; c++) {
                        assertFalse(table.sheetModel().styleAt(r, c).wrapText());
                    }
                }
                assertFalse(wrapButton.isSelected());
                table.getActionMap().get("xlsUndo").actionPerformed(null);
                assertTrue(table.sheetModel().styleAt(0, 0).wrapText());
                table.getActionMap().get("xlsSave").actionPerformed(null);
                return null;
            });
            await(() -> !editor.isModified());
        } finally {
            edt(() -> { editor.dispose(); return null; });
        }
        try (var reopened = WorkbookService.open(file)) {
            for (int r = 0; r <= 1; r++) {
                for (int c = 0; c <= 1; c++) {
                    assertTrue(reopened.styleAt(0, r, c).wrapText());
                }
            }
            assertEquals("A", reopened.readCell(0, 0, 0).displayText());
        }
    }

    @Test void wrapTextToolbarIsDisabledWhenWorkbookIsReadOnly() throws Exception {
        Path file = dir.resolve("wrap-readonly.xlsx");
        try (var wb = new XSSFWorkbook(); var out = Files.newOutputStream(file)) {
            var sheet = wb.createSheet("只读");
            var cell = sheet.createRow(0).createCell(0);
            cell.setCellValue("链接");
            var hyperlink = wb.getCreationHelper().createHyperlink(
                    org.apache.poi.common.usermodel.HyperlinkType.URL);
            hyperlink.setAddress("https://example.com");
            cell.setHyperlink(hyperlink);
            wb.write(out);
        }
        TestWindow window = new TestWindow();
        var editor = edt(() -> window.openEditor(file));
        try {
            edt(() -> {
                var table = current(editor);
                findFullscreenButton(editor.getComponent()).doClick(0);
                AbstractButton wrapButton = buttonWithText(window.panel, "自动换行");
                assertNotNull(wrapButton);
                assertFalse(wrapButton.isEnabled(), "只读工作簿应禁用自动换行");
                SheetTabBar bar = find(window.panel, SheetTabBar.class);
                assertNotNull(bar);
                assertFalse(buttonWithText(bar, "+").isEnabled(), "只读工作簿应禁用新建工作表");
                assertFalse(buttonWithText(bar.chooserForTest(), "删除当前工作表").isEnabled());
                assertFalse(table.isCellEditable(0, 0));
                buttonWithText(editor.getComponent(), "返回编辑器").doClick(0);
                assertSame(table, current(editor));
                assertFalse(editor.isModified());
                return null;
            });
        } finally {
            edt(() -> { editor.dispose(); return null; });
        }
    }

    @Test void sheetBarAddsDeletesSheetAndSupportsUndoRedoAndChooserJump() throws Exception {
        Path file = dir.resolve("sheet-bar.xlsx");
        try (var wb = new XSSFWorkbook(); var out = Files.newOutputStream(file)) {
            wb.createSheet("First").createRow(0).createCell(0).setCellValue("first");
            wb.createSheet("Second").createRow(0).createCell(0).setCellValue("second");
            wb.write(out);
        }
        var editor = edt(() -> open(file));
        try {
            edt(() -> {
                var tabs = find(editor.getComponent(), JTabbedPane.class);
                SheetTabBar bar = find(editor.getComponent(), SheetTabBar.class);
                assertNotNull(bar);
                assertEquals(2, tabs.getTabCount());
                AbstractButton add = buttonWithText(bar, "+");
                assertNotNull(add);
                add.doClick(0);
                assertEquals(3, tabs.getTabCount());
                assertEquals(2, tabs.getSelectedIndex());
                assertTrue(editor.isModified());
                assertEquals("", current(editor).sheetModel().cell(0, 0).displayText());

                current(editor).getActionMap().get("xlsUndo").actionPerformed(null);
                assertEquals(2, tabs.getTabCount());
                assertEquals(0, tabs.getSelectedIndex());
                assertFalse(editor.isModified());
                current(editor).getActionMap().get("xlsRedo").actionPerformed(null);
                assertEquals(3, tabs.getTabCount());
                assertEquals(2, tabs.getSelectedIndex());

                AbstractButton delete = buttonWithText(bar.chooserForTest(), "删除当前工作表");
                assertNotNull(delete);
                assertTrue(delete.isEnabled());
                delete.doClick(0);
                assertEquals(2, tabs.getTabCount());
                assertEquals(1, tabs.getSelectedIndex());
                assertEquals("Second", tabs.getTitleAt(1).replace(" (隐藏)", ""));
                current(editor).getActionMap().get("xlsUndo").actionPerformed(null);
                assertEquals(3, tabs.getTabCount());
                assertEquals(2, tabs.getSelectedIndex());
                current(editor).getActionMap().get("xlsRedo").actionPerformed(null);
                assertEquals(2, tabs.getTabCount());

                bar.chooseForTest(0);
                assertEquals(0, tabs.getSelectedIndex());
                assertTrue("first".equals(current(editor).sheetModel().cell(0, 0).displayText()),
                        current(editor).sheetModel().cell(0, 0).displayText());
                return null;
            });
        } finally {
            edt(() -> { editor.dispose(); return null; });
        }
    }

    @Test void lastFormulaIsPaintedAndEditable() throws Exception {
        String path = System.getenv("XLS_EDITOR_B15_COPY");
        Path file = path == null ? sample(true) : Path.of(path);
        edt(() -> {
            var editor = open(file);
            try {
                var table = (MergedCellTable) editor.getPreferredFocusedComponent();
                var model = table.sheetModel();
                assertEquals(model.cell(13, 1).displayText() + model.cell(12, 1).displayText(),
                        model.cell(14, 1).displayText());
                table.changeSelection(14, 1, false, false);
                assertEquals("=B14 & B13", find(editor.getComponent(), JTextArea.class).getText());
                table.setSize(table.getPreferredSize());
                Rectangle cell = table.getCellRect(14, 1, false);
                BufferedImage image = new BufferedImage(cell.width, cell.height, BufferedImage.TYPE_INT_RGB);
                Graphics2D g = image.createGraphics();
                try { g.translate(-cell.x, -cell.y); table.paint(g); } finally { g.dispose(); }
                int ink = 0;
                for (int x = 4; x < cell.width - 4; x++) for (int y = 3; y < cell.height - 3; y++) {
                    if ((image.getRGB(x, y) & 255) < 130) ink++;
                }
                assertTrue(ink > 10, "B15 必须绘制结果文字");
            } finally { editor.dispose(); }
            return null;
        });
    }
}
