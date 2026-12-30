package com.csuftt.xlseditor;

import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import javax.swing.JButton;
import javax.swing.JComponent;
import javax.swing.JLabel;
import javax.swing.JMenuItem;
import javax.swing.JTextField;
import javax.swing.KeyStroke;
import java.awt.Component;
import java.awt.Container;
import java.awt.Point;
import java.awt.Rectangle;
import java.awt.event.ActionEvent;
import java.awt.event.KeyEvent;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.List;
import java.util.concurrent.atomic.AtomicBoolean;

import static org.junit.jupiter.api.Assertions.*;

class SheetPopupMenuTest {
    @TempDir
    Path dir;

    private record Call(boolean rows, int index, int count, boolean insert) { }

    private static final class Fixture implements AutoCloseable {
        final WorkbookService service;
        final MergedCellTable table;
        final SheetRowHeader rowHeader;
        final SheetPopupMenu menu;
        final AtomicBoolean editable = new AtomicBoolean(true);
        final List<Call> calls = new ArrayList<>();

        Fixture(Path file) throws Exception {
            service = WorkbookService.open(file);
            SheetTableModel model = new SheetTableModel(service, service.sheets().get(0),
                    false, ignored -> { });
            table = new MergedCellTable(model);
            rowHeader = new SheetRowHeader(table, null);
            menu = new SheetPopupMenu(table, rowHeader, editable::get,
                    (rows, index, count, insert) -> calls.add(new Call(rows, index, count, insert)));
        }

        Point rowPoint(int row) {
            Rectangle rect = table.getCellRect(row, 0, false);
            return new Point(4, rect.y + 2);
        }

        Point columnPoint(int column) {
            Rectangle rect = table.getCellRect(0, column, false);
            return new Point(rect.x + 2, 5);
        }

        Point cellPoint(int row, int column) {
            Rectangle rect = table.getCellRect(row, column, false);
            return new Point(rect.x + 2, rect.y + 2);
        }

        @Override public void close() {
            try { service.close(); } catch (java.io.IOException ex) { throw new RuntimeException(ex); }
        }
    }

    private Fixture fixture() throws Exception {
        Path file = dir.resolve("popup-menu.xlsx");
        try (var workbook = new XSSFWorkbook(); var out = Files.newOutputStream(file)) {
            var sheet = workbook.createSheet("表1");
            sheet.createRow(0).createCell(0).setCellValue("A1");
            sheet.createRow(5).createCell(3).setCellValue("D6");
            workbook.write(out);
        }
        return new Fixture(file);
    }

    private static JComponent byRole(Component root, String role) {
        if (root instanceof JComponent component && role.equals(component.getClientProperty("xls.role"))) {
            return component;
        }
        if (root instanceof Container container) {
            for (Component child : container.getComponents()) {
                JComponent hit = byRole(child, role);
                if (hit != null) return hit;
            }
        }
        return null;
    }

    private static <T extends JComponent> T byRole(Component root, Class<T> type, String role) {
        JComponent hit = byRole(root, role);
        return hit == null ? null : type.isInstance(hit) ? type.cast(hit) : null;
    }

    private static JTextField field(Component menu, String insertPanelRole) {
        JComponent panel = byRole(menu, insertPanelRole);
        assertNotNull(panel, "找不到插入面板: " + insertPanelRole);
        JTextField field = byRole(panel, JTextField.class, "insert-count");
        assertNotNull(field, "找不到数量输入框: " + insertPanelRole);
        return field;
    }

    private static JButton button(Component menu, String insertPanelRole, String role) {
        JComponent panel = byRole(menu, insertPanelRole);
        assertNotNull(panel, "找不到插入面板: " + insertPanelRole);
        JButton button = byRole(panel, JButton.class, role);
        assertNotNull(button, "找不到按钮: " + role);
        return button;
    }

    private static JMenuItem item(Component root, String prefix) {
        if (root instanceof JMenuItem menuItem && menuItem.getText() != null
                && menuItem.getText().startsWith(prefix)) {
            return menuItem;
        }
        if (root instanceof Container container) {
            for (Component child : container.getComponents()) {
                JMenuItem hit = item(child, prefix);
                if (hit != null) return hit;
            }
        }
        return null;
    }

    private static String summary(Component menu) {
        JLabel label = byRole(menu, JLabel.class, "selection-summary");
        return label == null ? null : label.getText();
    }

    private static String error(Component menu) {
        JLabel label = byRole(menu, JLabel.class, "error");
        return label == null ? null : label.getText();
    }

    @Test
    void ordinaryCellKeepsOldMenuAndSingleUnitCalls() throws Exception {
        try (Fixture fixture = fixture()) {
            fixture.table.changeSelection(2, 1, false, false);

            assertTrue(fixture.menu.prepare(fixture.table, fixture.cellPoint(2, 1)));
            assertNull(fixture.table.axisSelection());
            assertEquals(2, fixture.table.getSelectedRow());
            assertEquals(1, fixture.table.getSelectedColumn());
            assertNull(byRole(fixture.menu, "insert-before"), "普通单元格不应出现新式插入控件");
            assertTrue(fixture.menu.getComponent(0) instanceof JMenuItem);
            assertTrue(((JMenuItem) fixture.menu.getComponent(0)).getText().startsWith("在上方插入行"));

            item(fixture.menu, "在上方插入行").doClick(0);
            item(fixture.menu, "在下方插入行").doClick(0);
            item(fixture.menu, "删除第 3 行").doClick(0);
            item(fixture.menu, "在左侧插入列").doClick(0);
            item(fixture.menu, "在右侧插入列").doClick(0);
            item(fixture.menu, "删除 B 列").doClick(0);

            assertEquals(List.of(
                    new Call(true, 2, 1, true),
                    new Call(true, 3, 1, true),
                    new Call(true, 2, 1, false),
                    new Call(false, 1, 1, true),
                    new Call(false, 2, 1, true),
                    new Call(false, 1, 1, false)), fixture.calls);
        }
    }

    @Test
    void rowHeaderKeepsRangeAndCallsOnceWithSelectionCount() throws Exception {
        try (Fixture fixture = fixture()) {
            fixture.table.selectAxis(true, 2, 4);
            assertTrue(fixture.menu.prepare(fixture.rowHeader, fixture.rowPoint(3)));

            MergedCellTable.AxisSelection axis = fixture.table.axisSelection();
            assertNotNull(axis);
            assertTrue(axis.rows());
            assertEquals(2, axis.first());
            assertEquals(4, axis.last());
            assertEquals(3, axis.count());
            assertEquals("已选第 3-5 行（共 3 行）", summary(fixture.menu));
            assertEquals("3", field(fixture.menu, "insert-before").getText());
            assertEquals("3", field(fixture.menu, "insert-after").getText());

            button(fixture.menu, "insert-before", "insert-confirm").doClick(0);
            assertEquals(List.of(new Call(true, 2, 3, true)), fixture.calls);

            assertTrue(fixture.menu.prepare(fixture.rowHeader, fixture.rowPoint(4)));
            button(fixture.menu, "insert-after", "insert-confirm").doClick(0);
            assertEquals(new Call(true, 5, 3, true), fixture.calls.get(1));

            assertTrue(fixture.menu.prepare(fixture.rowHeader, fixture.rowPoint(2)));
            JMenuItem delete = item(fixture.menu, "删除第 3-5 行");
            assertNotNull(delete);
            assertTrue(delete.getText().contains("3 行"));
            delete.doClick(0);
            assertEquals(new Call(true, 2, 3, false), fixture.calls.get(2));
            assertEquals(3, fixture.calls.size(), "上下插入和删除各应只调用一次");
        }
    }

    @Test
    void rowHeaderOutsideSelectionSelectsClickedRow() throws Exception {
        try (Fixture fixture = fixture()) {
            fixture.table.selectAxis(true, 2, 4);
            assertTrue(fixture.menu.prepare(fixture.rowHeader, fixture.rowPoint(8)));

            MergedCellTable.AxisSelection axis = fixture.table.axisSelection();
            assertNotNull(axis);
            assertTrue(axis.rows());
            assertEquals(8, axis.first());
            assertEquals(8, axis.last());
            assertEquals(1, axis.count());
            assertEquals("1", field(fixture.menu, "insert-before").getText());

            item(fixture.menu, "删除第 9 行").doClick(0);
            assertEquals(List.of(new Call(true, 8, 1, false)), fixture.calls);
        }
    }

    @Test
    void columnHeaderKeepsRangeAndOutsideSelectsClickedColumn() throws Exception {
        try (Fixture fixture = fixture()) {
            fixture.table.selectAxis(false, 1, 3);
            assertTrue(fixture.menu.prepare(fixture.table.getTableHeader(), fixture.columnPoint(2)));

            MergedCellTable.AxisSelection axis = fixture.table.axisSelection();
            assertNotNull(axis);
            assertFalse(axis.rows());
            assertEquals(1, axis.first());
            assertEquals(3, axis.last());
            assertEquals(3, axis.count());
            assertEquals("已选 B-D 列（共 3 列）", summary(fixture.menu));
            assertEquals("3", field(fixture.menu, "insert-before").getText());
            assertEquals("3", field(fixture.menu, "insert-after").getText());

            button(fixture.menu, "insert-before", "insert-confirm").doClick(0);
            assertEquals(List.of(new Call(false, 1, 3, true)), fixture.calls);

            assertTrue(fixture.menu.prepare(fixture.table.getTableHeader(), fixture.columnPoint(1)));
            button(fixture.menu, "insert-after", "insert-confirm").doClick(0);
            assertEquals(new Call(false, 4, 3, true), fixture.calls.get(1));

            assertTrue(fixture.menu.prepare(fixture.table.getTableHeader(), fixture.columnPoint(3)));
            JMenuItem delete = item(fixture.menu, "删除 B-D 列");
            assertNotNull(delete);
            assertTrue(delete.getText().contains("3 列"));
            delete.doClick(0);
            assertEquals(new Call(false, 1, 3, false), fixture.calls.get(2));
            assertEquals(3, fixture.calls.size());

            // 在整列选区之外右键列标题，应改为点击的新列。
            fixture.table.selectAxis(false, 1, 3);
            assertTrue(fixture.menu.prepare(fixture.table.getTableHeader(), fixture.columnPoint(6)));
            axis = fixture.table.axisSelection();
            assertNotNull(axis);
            assertFalse(axis.rows());
            assertEquals(6, axis.first());
            assertEquals(6, axis.last());
            assertEquals("1", field(fixture.menu, "insert-before").getText());
        }
    }

    @Test
    void tableBodyInsideAxisRangeUsesRangeMenuAndOutsideKeepsCellMenu() throws Exception {
        try (Fixture fixture = fixture()) {
            fixture.table.selectAxis(true, 2, 4);
            assertTrue(fixture.menu.prepare(fixture.table, fixture.cellPoint(3, 2)));
            MergedCellTable.AxisSelection axis = fixture.table.axisSelection();
            assertNotNull(axis);
            assertTrue(axis.rows());
            assertEquals(2, axis.first());
            assertEquals(4, axis.last());
            assertEquals("3", field(fixture.menu, "insert-before").getText());
            assertNotNull(item(fixture.menu, "删除第 3-5 行"));

            fixture.table.selectAxis(false, 1, 3);
            assertTrue(fixture.menu.prepare(fixture.table, fixture.cellPoint(2, 2)));
            axis = fixture.table.axisSelection();
            assertNotNull(axis);
            assertFalse(axis.rows());
            assertEquals(1, axis.first());
            assertEquals(3, axis.last());
            assertNotNull(item(fixture.menu, "删除 B-D 列"));

            assertTrue(fixture.menu.prepare(fixture.table, fixture.cellPoint(9, 0)));
            assertNull(fixture.table.axisSelection());
            assertEquals(9, fixture.table.getSelectedRow());
            assertEquals(0, fixture.table.getSelectedColumn());
            assertNull(byRole(fixture.menu, "insert-before"));
            item(fixture.menu, "在上方插入行").doClick(0);
            assertEquals(List.of(new Call(true, 9, 1, true)), fixture.calls);
        }
    }

    @Test
    void insertCountCanBeAdjustedTypedAndValidated() throws Exception {
        try (Fixture fixture = fixture()) {
            fixture.table.selectAxis(true, 2, 4);
            assertTrue(fixture.menu.prepare(fixture.rowHeader, fixture.rowPoint(3)));
            JTextField field = field(fixture.menu, "insert-before");

            button(fixture.menu, "insert-before", "count-decrease").doClick(0);
            assertEquals("2", field.getText());
            button(fixture.menu, "insert-before", "count-increase").doClick(0);
            assertEquals("3", field.getText());
            button(fixture.menu, "insert-before", "count-increase").doClick(0);
            assertEquals("4", field.getText());
            field.setText("7");
            button(fixture.menu, "insert-before", "insert-confirm").doClick(0);
            assertEquals(List.of(new Call(true, 2, 7, true)), fixture.calls);

            // 空值、非数字、0、负数、超大值都应给出提示且不调用回调。
            for (String invalid : List.of("", "abc", "0", "-1", "999999999999999999999")) {
                fixture.calls.clear();
                assertTrue(fixture.menu.prepare(fixture.rowHeader, fixture.rowPoint(3)));
                JTextField current = field(fixture.menu, "insert-before");
                current.setText(invalid);
                button(fixture.menu, "insert-before", "insert-confirm").doClick(0);
                assertTrue(fixture.calls.isEmpty(), "非法输入不应执行操作: " + invalid);
                assertNotNull(error(fixture.menu), "非法输入应显示提示: " + invalid);
                assertFalse(error(fixture.menu).isBlank());
            }

            // 超过格式上限（xlsx 最大行数）时拒绝。
            fixture.calls.clear();
            assertTrue(fixture.menu.prepare(fixture.rowHeader, fixture.rowPoint(3)));
            JTextField over = field(fixture.menu, "insert-before");
            over.setText(Integer.toString(fixture.table.sheetModel().maxRows()));
            button(fixture.menu, "insert-before", "insert-confirm").doClick(0);
            assertTrue(fixture.calls.isEmpty());
            assertTrue(error(fixture.menu).contains("最多可插入"));

            // 修正为合法值后可确认，且错误提示消失。
            over.setText("5");
            assertEquals("", error(fixture.menu));
            button(fixture.menu, "insert-before", "insert-confirm").doClick(0);
            assertEquals(List.of(new Call(true, 2, 5, true)), fixture.calls);

            // 数量下限为 1，上限处加号禁用。
            assertTrue(fixture.menu.prepare(fixture.rowHeader, fixture.rowPoint(3)));
            JTextField lower = field(fixture.menu, "insert-before");
            lower.setText("1");
            assertFalse(button(fixture.menu, "insert-before", "count-decrease").isEnabled());
            int limit = fixture.table.sheetModel().maxRows()
                    - Math.max(fixture.table.sheetModel().usedRows(), 2);
            lower.setText(Integer.toString(limit));
            assertFalse(button(fixture.menu, "insert-before", "count-increase").isEnabled());
            assertTrue(button(fixture.menu, "insert-before", "count-decrease").isEnabled());
        }
    }

    @Test
    void readOnlyDisablesControlsAndRechecksBeforeCalling() throws Exception {
        try (Fixture fixture = fixture()) {
            fixture.editable.set(false);
            fixture.table.selectAxis(true, 2, 4);
            assertTrue(fixture.menu.prepare(fixture.rowHeader, fixture.rowPoint(3)));
            assertTrue(summary(fixture.menu).contains("只读"));
            JTextField field = field(fixture.menu, "insert-before");
            assertFalse(field.isEnabled());
            assertFalse(field.isEditable());
            assertFalse(button(fixture.menu, "insert-before", "count-decrease").isEnabled());
            assertFalse(button(fixture.menu, "insert-before", "count-increase").isEnabled());
            assertFalse(button(fixture.menu, "insert-before", "insert-confirm").isEnabled());
            JMenuItem delete = item(fixture.menu, "删除第 3-5 行");
            assertNotNull(delete);
            assertFalse(delete.isEnabled());
            delete.doClick(0);
            button(fixture.menu, "insert-before", "insert-confirm").doClick(0);
            assertTrue(fixture.calls.isEmpty());

            // 菜单打开后才切换为只读，点击确认也必须拒绝。
            fixture.editable.set(true);
            assertTrue(fixture.menu.prepare(fixture.rowHeader, fixture.rowPoint(3)));
            fixture.editable.set(false);
            button(fixture.menu, "insert-before", "insert-confirm").doClick(0);
            assertTrue(fixture.calls.isEmpty());

            // 普通单元格旧菜单在只读时同样禁用。
            assertTrue(fixture.menu.prepare(fixture.table, fixture.cellPoint(2, 1)));
            for (Component component : fixture.menu.getComponents()) {
                if (component instanceof JMenuItem menuItem) {
                    assertFalse(menuItem.isEnabled());
                    menuItem.doClick(0);
                }
            }
            assertTrue(fixture.calls.isEmpty());
        }
    }

    @Test
    void cancelAndKeyboardBindingsDoNotInvokeHandler() throws Exception {
        try (Fixture fixture = fixture()) {
            assertTrue(fixture.menu.isFocusable());
            fixture.table.selectAxis(true, 2, 4);
            assertTrue(fixture.menu.prepare(fixture.rowHeader, fixture.rowPoint(3)));
            JTextField field = field(fixture.menu, "insert-before");

            assertEquals("xls-popup-cancel", field.getInputMap(JComponent.WHEN_FOCUSED)
                    .get(KeyStroke.getKeyStroke(KeyEvent.VK_ESCAPE, 0)));
            assertEquals("xls-popup-confirm", field.getInputMap(JComponent.WHEN_FOCUSED)
                    .get(KeyStroke.getKeyStroke(KeyEvent.VK_ENTER, 0)));
            assertNotNull(field.getActionMap().get("xls-popup-cancel"));
            assertNotNull(fixture.menu.getActionMap().get("xls-popup-cancel"));

            field.setText("9");
            field.getActionMap().get("xls-popup-cancel")
                    .actionPerformed(new ActionEvent(field, ActionEvent.ACTION_PERFORMED, "cancel"));
            assertTrue(fixture.calls.isEmpty(), "取消不应执行插入或删除");
            assertFalse(fixture.menu.isVisible());

            fixture.menu.cancelPopup();
            assertTrue(fixture.menu.prepare(fixture.rowHeader, fixture.rowPoint(3)));
            JTextField second = field(fixture.menu, "insert-before");
            second.setText("4");
            second.getActionMap().get("xls-popup-confirm")
                    .actionPerformed(new ActionEvent(second, ActionEvent.ACTION_PERFORMED, "confirm"));
            assertEquals(List.of(new Call(true, 2, 4, true)), fixture.calls);
        }
    }
}
