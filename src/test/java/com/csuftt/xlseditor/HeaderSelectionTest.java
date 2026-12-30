package com.csuftt.xlseditor;

import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.AfterEach;
import org.junit.jupiter.api.BeforeEach;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import javax.swing.JScrollPane;
import java.awt.Component;
import java.awt.Graphics2D;
import java.awt.Point;
import java.awt.Rectangle;
import java.awt.event.InputEvent;
import java.awt.event.MouseEvent;
import java.awt.image.BufferedImage;
import java.nio.file.Files;
import java.nio.file.Path;

import static org.junit.jupiter.api.Assertions.*;

class HeaderSelectionTest {
    @TempDir Path dir;

    private WorkbookService service;
    private MergedCellTable table;
    private SheetRowHeader rowHeader;
    private JScrollPane scrollPane;
    private int autoFitRow = -1;
    private int committedResizeRow = -1;

    @BeforeEach
    void setUp() throws Exception {
        Path file = dir.resolve("header-selection.xlsx");
        try (var workbook = new XSSFWorkbook(); var out = Files.newOutputStream(file)) {
            var sheet = workbook.createSheet("表");
            sheet.setColumnWidth(0, 8 * 256);
            sheet.setColumnWidth(1, 12 * 256);
            sheet.setColumnWidth(2, 16 * 256);
            for (int row = 0; row < 5; row++) {
                sheet.createRow(row).createCell(0).setCellValue("值" + row);
            }
            workbook.write(out);
        }
        service = WorkbookService.open(file);
        SheetTableModel model = new SheetTableModel(service, service.sheets().get(0), false, ignored -> { });
        table = new MergedCellTable(model);
        rowHeader = new SheetRowHeader(table, new SheetRowHeader.Listener() {
            @Override public void commitRowHeight(int row, int oldHeightPx, int newHeightPx) {
                committedResizeRow = row;
            }

            @Override public void autoFitRow(int row) {
                autoFitRow = row;
            }
        });
        scrollPane = new JScrollPane(table);
        scrollPane.setRowHeaderView(rowHeader);
        scrollPane.setSize(600, 400);
        scrollPane.doLayout();
        table.setSize(table.getPreferredSize());
        rowHeader.setSize(rowHeader.getPreferredSize());
        table.doLayout();
    }

    @AfterEach
    void tearDown() throws Exception {
        if (service != null) service.close();
    }

    @Test
    void axisSelectionRecordAndJTableIntervalsUseZeroBasedRange() {
        MergedCellTable.AxisSelection forward = new MergedCellTable.AxisSelection(true, 2, 5);
        assertEquals(2, forward.first());
        assertEquals(5, forward.last());
        assertEquals(4, forward.count());
        MergedCellTable.AxisSelection reverse = new MergedCellTable.AxisSelection(false, 5, 2);
        assertEquals(2, reverse.first());
        assertEquals(5, reverse.last());
        assertEquals(4, reverse.count());

        assertNull(table.axisSelection());
        int rowsBefore = table.getRowCount();
        int columnsBefore = table.getColumnCount();

        table.selectAxis(true, 2, 5);
        MergedCellTable.AxisSelection rows = table.axisSelection();
        assertNotNull(rows);
        assertTrue(rows.rows());
        assertEquals(2, rows.anchor());
        assertEquals(5, rows.lead());
        assertArrayEquals(new int[]{2, 3, 4, 5}, table.getSelectedRows());
        assertEquals(table.getColumnCount(), table.getSelectedColumns().length);
        assertEquals(0, table.getSelectedColumns()[0]);
        assertEquals(table.getColumnCount() - 1,
                table.getSelectedColumns()[table.getSelectedColumns().length - 1]);
        assertEquals(2, table.getSelectionModel().getAnchorSelectionIndex());
        assertEquals(5, table.getSelectionModel().getLeadSelectionIndex());
        assertEquals(0, table.getColumnModel().getSelectionModel().getLeadSelectionIndex());
        assertEquals(rowsBefore, table.getRowCount(), "整行选择不应触发行扩容");
        assertEquals(columnsBefore, table.getColumnCount(), "整行选择不应触发列扩容");

        table.selectAxis(false, 3, 1);
        MergedCellTable.AxisSelection columns = table.axisSelection();
        assertNotNull(columns);
        assertFalse(columns.rows());
        assertEquals(3, columns.anchor());
        assertEquals(1, columns.lead());
        assertEquals(1, columns.first());
        assertEquals(3, columns.last());
        assertEquals(3, columns.count());
        assertArrayEquals(new int[]{1, 2, 3}, table.getSelectedColumns());
        assertEquals(table.getRowCount(), table.getSelectedRows().length);
        assertEquals(0, table.getSelectedRows()[0]);
        assertEquals(table.getRowCount() - 1,
                table.getSelectedRows()[table.getSelectedRows().length - 1]);
        assertEquals(0, table.getSelectionModel().getLeadSelectionIndex());
        assertEquals(1, table.getColumnModel().getSelectionModel().getLeadSelectionIndex());
        assertEquals(3, table.getColumnModel().getSelectionModel().getAnchorSelectionIndex());
        assertEquals(rowsBefore, table.getRowCount(), "整列选择不应触发行扩容");
        assertEquals(columnsBefore, table.getColumnCount(), "整列选择不应触发列扩容");
    }

    @Test
    void selectAxisDoesNotAutoScroll() {
        var viewport = scrollPane.getViewport();
        viewport.setViewPosition(new Point(0, 0));
        Point before = viewport.getViewPosition();
        int rowsBefore = table.getRowCount();
        int columnsBefore = table.getColumnCount();

        table.selectAxis(false, 20, 20);

        assertEquals(before, viewport.getViewPosition());
        assertEquals(rowsBefore, table.getRowCount());
        assertEquals(columnsBefore, table.getColumnCount());
    }

    @Test
    void rowHeaderClicksSelectRowsWithFixedShiftAnchor() {
        press(rowHeader, 5, rowCenterY(2), false, MouseEvent.BUTTON1);
        MergedCellTable.AxisSelection axis = table.axisSelection();
        assertNotNull(axis);
        assertTrue(axis.rows());
        assertEquals(2, axis.anchor());
        assertEquals(2, axis.lead());
        assertArrayEquals(new int[]{2}, table.getSelectedRows());

        press(rowHeader, 5, rowCenterY(5), true, MouseEvent.BUTTON1);
        axis = table.axisSelection();
        assertNotNull(axis);
        assertEquals(2, axis.anchor(), "Shift 后锚点保持固定");
        assertEquals(5, axis.lead());
        assertEquals(2, axis.first());
        assertEquals(5, axis.last());
        assertEquals(4, axis.count());
        assertArrayEquals(new int[]{2, 3, 4, 5}, table.getSelectedRows());

        press(rowHeader, 5, rowCenterY(0), true, MouseEvent.BUTTON1);
        axis = table.axisSelection();
        assertNotNull(axis);
        assertEquals(2, axis.anchor(), "反向 Shift 连选时锚点保持固定");
        assertEquals(0, axis.lead());
        assertEquals(0, axis.first());
        assertEquals(2, axis.last());
        assertArrayEquals(new int[]{0, 1, 2}, table.getSelectedRows());

        press(rowHeader, 5, rowCenterY(1), false, MouseEvent.BUTTON1);
        axis = table.axisSelection();
        assertNotNull(axis);
        assertEquals(1, axis.anchor());
        assertEquals(1, axis.lead());
        assertArrayEquals(new int[]{1}, table.getSelectedRows());
    }

    @Test
    void columnHeaderClicksSelectColumnsWithFixedShiftAnchor() {
        var header = table.getTableHeader();

        press(header, columnCenterX(3), 5, false, MouseEvent.BUTTON1);
        MergedCellTable.AxisSelection axis = table.axisSelection();
        assertNotNull(axis);
        assertFalse(axis.rows());
        assertEquals(3, axis.anchor());
        assertEquals(3, axis.lead());
        assertArrayEquals(new int[]{3}, table.getSelectedColumns());
        assertEquals(table.getRowCount(), table.getSelectedRows().length);

        press(header, columnCenterX(5), 5, true, MouseEvent.BUTTON1);
        axis = table.axisSelection();
        assertNotNull(axis);
        assertEquals(3, axis.anchor(), "Shift 后锚点保持固定");
        assertEquals(5, axis.lead());
        assertArrayEquals(new int[]{3, 4, 5}, table.getSelectedColumns());

        press(header, columnCenterX(1), 5, true, MouseEvent.BUTTON1);
        axis = table.axisSelection();
        assertNotNull(axis);
        assertEquals(3, axis.anchor(), "反向 Shift 连选时锚点保持固定");
        assertEquals(1, axis.lead());
        assertArrayEquals(new int[]{1, 2, 3}, table.getSelectedColumns());
        assertEquals(3, table.getColumnModel().getSelectionModel().getAnchorSelectionIndex());
        assertEquals(1, table.getColumnModel().getSelectionModel().getLeadSelectionIndex());
    }

    @Test
    void cellSelectionExitsAxisSelection() {
        table.selectAxis(true, 1, 3);
        assertNotNull(table.axisSelection());

        table.changeSelection(2, 4, false, false);

        assertNull(table.axisSelection());
        assertArrayEquals(new int[]{2}, table.getSelectedRows());
        assertArrayEquals(new int[]{4}, table.getSelectedColumns());
    }

    @Test
    void resizeEdgeDragAndDoubleClickDoNotSelect() {
        int boundaryY = table.totalRowHeight(0, 0);
        press(rowHeader, 5, boundaryY - 1, false, MouseEvent.BUTTON1);
        drag(rowHeader, 5, boundaryY + 6);
        release(rowHeader, 5, boundaryY + 6, MouseEvent.BUTTON1);
        assertNull(table.axisSelection(), "行高边缘拖动不能选中行");
        assertEquals(0, committedResizeRow);

        autoFitRow = -1;
        boundaryY = table.totalRowHeight(0, 0);
        press(rowHeader, 5, boundaryY - 1, false, MouseEvent.BUTTON1);
        release(rowHeader, 5, boundaryY - 1, MouseEvent.BUTTON1);
        click(rowHeader, 5, boundaryY - 1, 2);
        assertNull(table.axisSelection(), "行高边缘双击自适应不能选中行");
        assertEquals(0, autoFitRow);

        table.changeSelection(1, 1, false, false);
        var header = table.getTableHeader();
        Rectangle column = header.getHeaderRect(2);
        int edgeX = column.x + column.width - 1;
        press(header, edgeX, 5, false, MouseEvent.BUTTON1);
        drag(header, edgeX + 8, 5);
        release(header, edgeX + 8, 5, MouseEvent.BUTTON1);
        assertNull(table.axisSelection(), "列宽边缘拖动不能选中列");
        assertEquals(1, table.getSelectedRow());
        assertEquals(1, table.getSelectedColumn());

        column = header.getHeaderRect(2);
        edgeX = column.x + column.width - 1;
        press(header, edgeX, 5, false, MouseEvent.BUTTON1);
        release(header, edgeX, 5, MouseEvent.BUTTON1);
        click(header, edgeX, 5, 2);
        assertNull(table.axisSelection(), "列宽边缘双击自适应不能选中列");
        assertEquals(1, table.getSelectedRow());
        assertEquals(1, table.getSelectedColumn());
    }

    @Test
    void rightClickOnHeaderDoesNotCollapseSelection() {
        table.selectAxis(true, 1, 2);
        press(rowHeader, 5, rowCenterY(4), false, MouseEvent.BUTTON3);
        assertTrue(table.axisSelection().rows());
        assertEquals(1, table.axisSelection().anchor());
        assertEquals(2, table.axisSelection().lead());

        press(table.getTableHeader(), columnCenterX(4), 5, false, MouseEvent.BUTTON3);
        assertNotNull(table.axisSelection());
        assertTrue(table.axisSelection().rows());
        assertArrayEquals(new int[]{1, 2}, table.getSelectedRows());
    }

    @Test
    void selectionSurvivesScrollDrivenModelExpansion() {
        int rows = table.getRowCount();
        int columns = table.getColumnCount();
        table.selectAxis(false, 1, 1);
        assertEquals(rows, table.getRowCount());
        assertEquals(columns, table.getColumnCount());

        assertTrue(table.ensureVisibleCell(rows + 70, columns + 15));
        assertTrue(table.getRowCount() > rows);
        assertTrue(table.getColumnCount() > columns);
        MergedCellTable.AxisSelection axis = table.axisSelection();
        assertNotNull(axis);
        assertFalse(axis.rows());
        assertEquals(1, axis.anchor());
        assertEquals(1, axis.lead());
        assertArrayEquals(new int[]{1}, table.getSelectedColumns());
        assertEquals(table.getRowCount(), table.getSelectedRows().length,
                "模型扩展后整列选区仍覆盖全部行");
        assertTrue(table.isRowSelected(table.getRowCount() - 1));
        assertTrue(table.isColumnSelected(1));

        table.selectAxis(true, 2, 4);
        int rowsAfter = table.getRowCount();
        int columnsAfter = table.getColumnCount();
        assertEquals(rowsAfter, table.getRowCount());
        assertEquals(columnsAfter, table.getColumnCount());
        assertTrue(table.ensureVisibleCell(0, columnsAfter + 10));
        assertTrue(table.getColumnCount() > columnsAfter);
        assertArrayEquals(new int[]{2, 3, 4}, table.getSelectedRows());
        int[] selectedColumns = table.getSelectedColumns();
        assertEquals(table.getColumnCount(), selectedColumns.length,
                "模型扩展后整行选区仍覆盖全部列");
        assertEquals(0, selectedColumns[0]);
        assertEquals(table.getColumnCount() - 1, selectedColumns[selectedColumns.length - 1]);
        assertEquals(rowsAfter, table.getRowCount());
    }

    @Test
    void headersHighlightOnlyAxisRange() {
        table.selectAxis(false, 1, 2);
        var renderer = table.getTableHeader().getDefaultRenderer();
        assertEquals(XlsTheme.HEADER_BACKGROUND, headerRenderer(renderer, 0).getBackground());
        assertEquals(XlsTheme.ACCENT_SOFT, headerRenderer(renderer, 1).getBackground());
        assertEquals(XlsTheme.ACCENT_SOFT, headerRenderer(renderer, 2).getBackground());
        assertEquals(XlsTheme.HEADER_BACKGROUND, headerRenderer(renderer, 3).getBackground());

        table.selectAxis(true, 1, 2);
        for (int column = 0; column < 4; column++) {
            assertEquals(XlsTheme.HEADER_BACKGROUND,
                    headerRenderer(renderer, column).getBackground(),
                    "整行选区不高亮列号");
        }

        BufferedImage rowHeaderImage = renderRowHeader();
        assertEquals(XlsTheme.HEADER_BACKGROUND.getRGB(), pixelAtRow(rowHeaderImage, 0));
        assertEquals(XlsTheme.ACCENT_SOFT.getRGB(), pixelAtRow(rowHeaderImage, 1));
        assertEquals(XlsTheme.ACCENT_SOFT.getRGB(), pixelAtRow(rowHeaderImage, 2));
        assertEquals(XlsTheme.HEADER_BACKGROUND.getRGB(), pixelAtRow(rowHeaderImage, 3));

        table.selectAxis(false, 1, 2);
        rowHeaderImage = renderRowHeader();
        assertEquals(XlsTheme.HEADER_BACKGROUND.getRGB(), pixelAtRow(rowHeaderImage, 1),
                "整列选区不高亮行号");
    }

    @Test
    void axisSelectionPaintsBlockTintAndOuterBorderWithoutPerCellOutlines() {
        int width = Math.max(600, table.getWidth());
        int height = 240;
        table.setBackground(java.awt.Color.WHITE);

        BufferedImage plain = renderTable(width, height);
        Rectangle emptyCell = table.getCellRect(1, 4, false);
        int interiorX = emptyCell.x + emptyCell.width / 2;
        int interiorY = emptyCell.y + emptyCell.height / 2;
        int plainInterior = plain.getRGB(interiorX, interiorY);

        table.selectAxis(true, 1, 1);
        BufferedImage selected = renderTable(width, height);

        assertNotEquals(plainInterior, selected.getRGB(interiorX, interiorY),
                "整行选区应在单元格上绘制淡灰绿遮罩");
        assertNotEquals(XlsTheme.ACCENT.getRGB(), selected.getRGB(interiorX, interiorY),
                "遮罩不应是实心绿色");
        assertEquals(XlsTheme.ACCENT.getRGB(), selected.getRGB(interiorX, emptyCell.y),
                "选区外框顶部为绿色");
        assertEquals(XlsTheme.ACCENT.getRGB(), selected.getRGB(0, interiorY),
                "选区外框左侧为绿色");
        int boundaryX = emptyCell.x + emptyCell.width - 1;
        assertNotEquals(XlsTheme.ACCENT.getRGB(), selected.getRGB(boundaryX, interiorY),
                "单元格之间不应绘制每格绿色边框");
    }

    private Component headerRenderer(javax.swing.table.TableCellRenderer renderer, int column) {
        return renderer.getTableCellRendererComponent(table, table.getColumnName(column),
                false, false, -1, column);
    }

    private BufferedImage renderRowHeader() {
        rowHeader.setSize(rowHeader.getPreferredSize());
        BufferedImage image = new BufferedImage(Math.max(1, rowHeader.getWidth()),
                Math.max(1, rowHeader.getHeight()), BufferedImage.TYPE_INT_RGB);
        Graphics2D graphics = image.createGraphics();
        try {
            rowHeader.paint(graphics);
        } finally {
            graphics.dispose();
        }
        return image;
    }

    private int pixelAtRow(BufferedImage image, int row) {
        int y = table.totalRowHeight(0, row - 1) + 5;
        return image.getRGB(2, y);
    }

    private BufferedImage renderTable(int width, int height) {
        BufferedImage image = new BufferedImage(width, height, BufferedImage.TYPE_INT_RGB);
        Graphics2D graphics = image.createGraphics();
        try {
            table.paint(graphics);
        } finally {
            graphics.dispose();
        }
        return image;
    }

    private int rowCenterY(int row) {
        return table.totalRowHeight(0, row - 1) + table.getRowHeight(row) / 2;
    }

    private int columnCenterX(int column) {
        var header = table.getTableHeader();
        Rectangle rect = header.getHeaderRect(column);
        return rect.x + Math.max(4, rect.width / 2);
    }

    private static void press(Component target, int x, int y, boolean shift, int button) {
        dispatch(target, MouseEvent.MOUSE_PRESSED, x, y, shift, 1, button);
    }

    private static void drag(Component target, int x, int y) {
        int modifiers = InputEvent.BUTTON1_DOWN_MASK;
        MouseEvent event = new MouseEvent(target, MouseEvent.MOUSE_DRAGGED,
                System.currentTimeMillis(), modifiers, x, y, 0, false, MouseEvent.NOBUTTON);
        target.dispatchEvent(event);
    }

    private static void release(Component target, int x, int y, int button) {
        dispatch(target, MouseEvent.MOUSE_RELEASED, x, y, false, 1, button);
    }

    private static void click(Component target, int x, int y, int clickCount) {
        dispatch(target, MouseEvent.MOUSE_CLICKED, x, y, false, clickCount, MouseEvent.BUTTON1);
    }

    private static void dispatch(Component target, int id, int x, int y,
                                 boolean shift, int clickCount, int button) {
        int modifiers = (shift ? InputEvent.SHIFT_DOWN_MASK : 0)
                | (button == MouseEvent.BUTTON1 ? InputEvent.BUTTON1_DOWN_MASK : 0)
                | (button == MouseEvent.BUTTON3 ? InputEvent.BUTTON3_DOWN_MASK : 0);
        MouseEvent event = new MouseEvent(target, id, System.currentTimeMillis(), modifiers,
                x, y, clickCount, false, button);
        target.dispatchEvent(event);
    }
}
