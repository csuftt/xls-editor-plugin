package com.csuftt.xlseditor;

import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import javax.swing.JTable;
import java.awt.Graphics2D;
import java.awt.Point;
import java.awt.Rectangle;
import java.awt.image.BufferedImage;
import java.nio.file.Files;
import java.nio.file.Path;

import static org.junit.jupiter.api.Assertions.*;

class WorkbookUiModelTest {
    @Test
    void mergedGeometryStylesAndRenderingFollowWorkbookLayout() throws Exception {
        Path file = Files.createTempFile("xls-editor-ui-", ".xlsx");
        try {
            try (Workbook wb = new XSSFWorkbook(); var out = Files.newOutputStream(file)) {
                var sheet = wb.createSheet("布局");
                sheet.setColumnWidth(0, 25 * 256);
                sheet.setColumnWidth(1, 40 * 256);
                sheet.setColumnWidth(2, 15 * 256);
                CellStyle wrapped = wb.createCellStyle();
                wrapped.setWrapText(true);
                var row0 = sheet.createRow(0);
                row0.setHeightInPoints(30);
                var anchor = row0.createCell(0);
                anchor.setCellValue("合并标题");
                anchor.setCellStyle(wrapped);
                sheet.addMergedRegion(new CellRangeAddress(0, 1, 0, 1));
                var row1 = sheet.createRow(1);
                row1.setHeightInPoints(40);
                sheet.createRow(2).createCell(0).setCellValue("溢出标题内容非常长需要跨列显示");
                sheet.getRow(2).createCell(2).setCellFormula("1+2");
                wb.write(out);
            }
            try (WorkbookService service = WorkbookService.open(file)) {
                assertTrue(service.readOnlyReasons().isEmpty());
                WorkbookService.SheetInfo info = service.sheets().get(0);
                SheetTableModel model = new SheetTableModel(service, info, false, ignored -> { });
                MergedCellTable table = new MergedCellTable(model);
                int width0 = table.getColumnModel().getColumn(0).getWidth();
                int width1 = table.getColumnModel().getColumn(1).getWidth();
                int height0 = table.getRowHeight(0);
                int height1 = table.getRowHeight(1);
                assertTrue(width0 > 100);
                assertTrue(width1 > width0);
                assertEquals(Math.round(30 * 96f / 72f), height0);
                assertEquals(Math.round(40 * 96f / 72f), height1);

                Rectangle merged = table.getCellRect(0, 0, false);
                assertEquals(width0 + width1, merged.width);
                assertEquals(height0 + height1, merged.height);
                Point coveredPoint = new Point(merged.x + width0 + 5, merged.y + height0 + 5);
                assertEquals(0, table.columnAtPoint(coveredPoint));
                assertEquals(0, table.rowAtPoint(coveredPoint));
                assertFalse(model.isCellEditable(0, 1), "covered cell must not be editable");
                assertTrue(model.isCellEditable(0, 0));
                assertTrue(table.overflowAvailableWidth(2, 0) > width0,
                        "long un-wrapped text should overflow into the adjacent empty column");
                assertTrue(table.editCellAt(0, 0), "editable cell should accept editCellAt");
                assertNotNull(table.getEditorComponent(), "editor component must be created");
                table.removeEditor();

                CellValue formula = model.cell(2, 2);
                assertEquals(CellValue.Kind.FORMULA, formula.kind());
                assertEquals("3", formula.displayText());
                assertEquals("=1+2", formula.editText());
                assertEquals(XlsTheme.SURFACE, table.getBackground());
                assertEquals(XlsTheme.TEXT, table.getForeground());
                table.setRowSelectionInterval(2, 2);
                table.setColumnSelectionInterval(0, 0);
                var selectedHeader = table.getTableHeader().getDefaultRenderer()
                        .getTableCellRendererComponent(table, "A", false, false, -1, 0);
                assertEquals(XlsTheme.ACCENT_SOFT, selectedHeader.getBackground());
                var plainHeader = table.getTableHeader().getDefaultRenderer()
                        .getTableCellRendererComponent(table, "B", false, false, -1, 1);
                assertEquals(XlsTheme.HEADER_BACKGROUND, plainHeader.getBackground());

                table.setSize(900, 500);
                table.setBackground(java.awt.Color.MAGENTA);
                table.doLayout();
                BufferedImage image = new BufferedImage(900, 500, BufferedImage.TYPE_INT_ARGB);
                Graphics2D graphics = image.createGraphics();
                try {
                    table.paint(graphics);
                } finally {
                    graphics.dispose();
                }
                assertNotEquals(0, image.getRGB(5, 5), "rendered workbook must not be transparent");
                assertNotEquals(java.awt.Color.MAGENTA.getRGB(),
                        image.getRGB(merged.x + width0 + 5, merged.y + height0 + 5),
                        "merged anchor must paint across the whole merged rectangle");
                int selectedRowY = height0 + height1;
                assertEquals(XlsTheme.ACCENT.getRGB(), image.getRGB(1, selectedRowY + 1),
                        "selected cell must use the WPS-like green outline");
                assertEquals(JTable.AUTO_RESIZE_OFF, table.getAutoResizeMode());
            }
        } finally {
            Files.deleteIfExists(file);
        }
    }
}
