package com.csuftt.xlseditor;

import com.intellij.testFramework.LightVirtualFile;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import javax.swing.*;
import java.awt.*;
import java.awt.Point;
import java.awt.Rectangle;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.concurrent.Callable;
import java.util.concurrent.FutureTask;

import static org.junit.jupiter.api.Assertions.*;

class StructureViewStateTest {
    @TempDir Path dir;

    private Path file() throws Exception {
        Path file = dir.resolve("view.xlsx");
        try (var wb = new XSSFWorkbook(); var out = Files.newOutputStream(file)) {
            var sheet = wb.createSheet("表");
            for (int r = 0; r < 600; r++) {
                var row = sheet.createRow(r);
                for (int c = 0; c < 25; c++) row.createCell(c).setCellValue("R" + r + "C" + c);
            }
            var other = wb.createSheet("另一表");
            for (int r = 0; r < 240; r++) {
                var row = other.createRow(r);
                for (int c = 0; c < 16; c++) row.createCell(c).setCellValue("S2R" + r + "C" + c);
            }
            wb.write(out);
        }
        return file;
    }

    private static <T> T edt(Callable<T> task) throws Exception {
        var future = new FutureTask<>(task);
        SwingUtilities.invokeAndWait(future);
        return future.get();
    }

    private static <T> T find(Component component, Class<T> type) {
        if (type.isInstance(component)) return type.cast(component);
        if (component instanceof Container container) for (var child : container.getComponents()) {
            T found = find(child, type);
            if (found != null) return found;
        }
        return null;
    }

    private static void flushQueuedEdtWork() {
        var loop = Toolkit.getDefaultToolkit().getSystemEventQueue().createSecondaryLoop();
        SwingUtilities.invokeLater(loop::exit);
        loop.enter();
    }

    private static MergedCellTable current(XlsFileEditor editor) {
        return (MergedCellTable) editor.getPreferredFocusedComponent();
    }

    private static void waitForView(SheetTabProbe probe) throws Exception {
        long deadline = System.nanoTime() + 5_000_000_000L;
        while (System.nanoTime() < deadline) {
            flushQueuedEdtWork();
            if (probe.ready()) return;
            Thread.sleep(15);
        }
        fail("视口组件在超时后仍未布局");
    }

    @FunctionalInterface private interface SheetTabProbe { boolean ready() throws Exception; }

    private static void insert(XlsFileEditor editor, MergedCellTable table, boolean rows, int index, int count) {
        var menu = (SheetPopupMenu) table.getComponentPopupMenu();
        if (rows) {
            var tab = (JTabbedPane) find(editor.getComponent(), JTabbedPane.class);
            var scroll = (JScrollPane) tab.getComponentAt(tab.getSelectedIndex());
            var header = scroll.getRowHeader().getView();
            int row = Math.min(index, table.getRowCount() - 1);
            Rectangle cell = table.getCellRect(row, 0, true);
            assertTrue(menu.prepare(header, new Point(3, cell.y + 6)));
        } else {
            var header = table.getTableHeader();
            int col = Math.min(index, table.getColumnCount() - 1);
            Rectangle cell = header.getHeaderRect(col);
            assertTrue(menu.prepare(header, new Point(cell.x + 12, cell.y + 4)));
        }
        SheetPopupMenu.CountInfo info = menu.countInfoForTest(rows, true);
        assertNotNull(info);
        info.field().setText(Integer.toString(count));
        info.confirm().doClick(0);
    }

    @Test void batchStructureChangesKeepViewportAnchorAndSelection() throws Exception {
        Path file = file();
        var editor = edt(() -> {
            var virtual = new LightVirtualFile("view.xlsx") {
                @Override public boolean isInLocalFileSystem() { return true; }
                @Override public String getPath() { return file.toString(); }
            };
            return new XlsFileEditor(virtual);
        });
        try {
            edt(() -> {
                var tabs = (JTabbedPane) find(editor.getComponent(), JTabbedPane.class);
                tabs.setSize(900, 700);
                tabs.doLayout();
                for (int i = 0; i < tabs.getTabCount(); i++) {
                    Component component = tabs.getComponentAt(i);
                    if (component instanceof JScrollPane scroll) {
                        scroll.setSize(900, 700);
                        scroll.doLayout();
                        MergedCellTable table = (MergedCellTable) scroll.getViewport().getView();
                        table.setSize(table.getPreferredSize());
                        table.doLayout();
                    }
                }
                var table = current(editor);
                var tabsPane = tabs;
                var scroll = (JScrollPane) tabsPane.getComponentAt(0);
                var viewport = scroll.getViewport();
                var formula = find(editor.getComponent(), JTextArea.class);
                table.ensureVisibleCell(200, 10);
                viewport.setViewPosition(new Point(table.getCellRect(100, 8, true).x + 9,
                        table.getCellRect(100, 8, true).y + 7));
                table.changeSelection(130, 5, false, false);
                var otherScroll = (JScrollPane) tabs.getComponentAt(1);
                MergedCellTable other = (MergedCellTable) otherScroll.getViewport().getView();
                other.ensureVisibleCell(160, 8);
                otherScroll.getViewport().setViewPosition(new Point(other.getCellRect(70, 4, true).x + 6,
                        other.getCellRect(70, 4, true).y + 8));
                return null;
            });
            waitForView(() -> edt(() -> {
                var tabs = (JTabbedPane) find(editor.getComponent(), JTabbedPane.class);
                var scroll = (JScrollPane) tabs.getComponentAt(0);
                var table = (MergedCellTable) scroll.getViewport().getView();
                return scroll.getViewport().getExtentSize().width > 0 && table.getWidth() > 0;
            }));
            edt(() -> {
                var tabs = (JTabbedPane) find(editor.getComponent(), JTabbedPane.class);
                var scroll = (JScrollPane) tabs.getComponentAt(0);
                var table = current(editor);
                var viewport = scroll.getViewport();
                table.selectAxis(true, 130, 132);
                Rectangle beforeAnchor = table.getCellRect(100, 8, true);
                Point beforePosition = viewport.getViewPosition();
                int topRow = table.rowAtPoint(new Point(beforePosition.x + 1, beforePosition.y));
                int topColumn = table.columnAtPoint(new Point(beforePosition.x, beforePosition.y + 1));
                var otherScroll = (JScrollPane) tabs.getComponentAt(1);
                otherScroll.setSize(900, 650);
                otherScroll.doLayout();
                otherScroll.getViewport().doLayout();
                MergedCellTable other = (MergedCellTable) otherScroll.getViewport().getView();
                other.setSize(other.getPreferredSize());
                other.doLayout();
                otherScroll.getViewport().setViewPosition(new Point(6, 8));
                Point otherPosition = otherScroll.getViewport().getViewPosition();
                var menu = (SheetPopupMenu) table.getComponentPopupMenu();
                Component rowHeader = scroll.getRowHeader().getView();
                table.selectAxis(true, 50, 50);
                Rectangle row = table.getCellRect(50, 0, true);
                assertTrue(menu.prepare(rowHeader, new Point(2, row.y + 5)));
                var count = menu.countInfoForTest(true, true);
                count.field().setText("3");
                count.confirm().doClick(0);
                flushQueuedEdtWork();
                editor.getComponent().setSize(900, 700);
                editor.getComponent().doLayout();
                tabs.doLayout();
                for (int sheet = 0; sheet < tabs.getTabCount(); sheet++) {
                    JScrollPane pane = (JScrollPane) tabs.getComponentAt(sheet);
                    pane.setSize(900, 650);
                    pane.doLayout();
                    pane.getViewport().doLayout();
                    MergedCellTable updated = (MergedCellTable) pane.getViewport().getView();
                    updated.setSize(updated.getPreferredSize());
                    updated.doLayout();
                }
                table = current(editor);
                scroll = (JScrollPane) tabs.getComponentAt(0);
                flushQueuedEdtWork();
                int selectedRowAfter = table.getSelectedRow();
                int selectedColumnAfter = table.getSelectedColumn();
                int movedAnchorRow = ViewAnchorMath.afterInsert(topRow, 50, 3);
                Rectangle afterAnchor = table.getCellRect(movedAnchorRow, topColumn, true);
                assertEquals(topRow + 3, movedAnchorRow);
                int expectedScreenX = beforeAnchor.x - beforePosition.x;
                int expectedScreenY = beforeAnchor.y - beforePosition.y;
                int restoredViewX = ViewAnchorMath.viewOrigin(afterAnchor.x, -expectedScreenX);
                int restoredViewY = ViewAnchorMath.viewOrigin(afterAnchor.y, -expectedScreenY);
                assertEquals(expectedScreenX, ViewAnchorMath.screenCoordinate(afterAnchor.x, 0, restoredViewX),
                        "水平方向插入补偿保持旧首屏单元格的屏幕偏移");
                assertEquals(expectedScreenY, ViewAnchorMath.screenCoordinate(afterAnchor.y, 0, restoredViewY),
                        "垂直方向插入补偿保持旧首屏单元格的屏幕偏移");
                assertEquals(53, selectedRowAfter);
                assertEquals(0, selectedColumnAfter);
                assertEquals(selectedRowAfter, table.getSelectedRow());
                assertEquals(selectedColumnAfter, table.getSelectedColumn());

                table.selectAxis(true, 70, 72);
                int[] oldRows = table.getSelectedRows();
                int[] oldColumns = table.getSelectedColumns();
                Point pos = scroll.getViewport().getViewPosition();
                var first = table.getCellRect(70, 0, true);
                menu = (SheetPopupMenu) table.getComponentPopupMenu();
                assertTrue(menu.prepare(rowHeader, new Point(2, first.y + 5)));
                menu.countInfoForTest(true, true).field().setText("2");
                menu.countInfoForTest(true, true).confirm().doClick(0);
                table = current(editor);
                flushQueuedEdtWork();
                assertNotNull(table.axisSelection());
                assertArrayEquals(new int[]{72, 73, 74}, table.getSelectedRows(),
                        "插入选区前两行时，旧选区整体平移并保留锚点关系");
                assertArrayEquals(oldColumns, table.getSelectedColumns());
                assertEquals(pos, scroll.getViewport().getViewPosition(),
                        "视口内的结构编辑不应改变首屏位置");
                var otherScrollAfter = (JScrollPane) tabs.getComponentAt(1);
                assertEquals(otherPosition, otherScrollAfter.getViewport().getViewPosition(),
                        "其他 Sheet 的视口不应随结构变化重置");

                table.selectAxis(false, 5, 7);
                menu = (SheetPopupMenu) table.getComponentPopupMenu();
                var header = table.getTableHeader();
                Rectangle col = header.getHeaderRect(6);
                assertTrue(menu.prepare(header, new Point(col.x + 12, col.y + 5)));
                assertNotNull(menu.countInfoForTest(false, true), "列表头选区应显示插入数量控制");
                menu.countInfoForTest(false, true).field().setText("2");
                menu.countInfoForTest(false, true).confirm().doClick(0);
                table = current(editor);
                flushQueuedEdtWork();
                assertNotNull(table.axisSelection());
                assertArrayEquals(new int[]{7, 8, 9}, table.getSelectedColumns());
                assertEquals(pos, ((JScrollPane) tabs.getComponentAt(0)).getViewport().getViewPosition(),
                        "当前视口内操作不应让画面跳到新增区域");
                assertEquals(otherPosition, ((JScrollPane) tabs.getComponentAt(1)).getViewport().getViewPosition(),
                        "插列后其他工作表的视口保持不变");
                return null;
            });
        } finally {
            edt(() -> { editor.dispose(); return null; });
        }
    }
}
