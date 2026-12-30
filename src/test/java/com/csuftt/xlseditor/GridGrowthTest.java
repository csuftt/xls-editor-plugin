package com.csuftt.xlseditor;

import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.awt.Graphics2D;
import java.awt.Rectangle;
import java.awt.image.BufferedImage;
import java.nio.file.Files;
import java.nio.file.Path;

import static org.junit.jupiter.api.Assertions.*;

class GridGrowthTest {
    @Test
    void initialReservedRangeIsSeparateFromUsedCells() throws Exception {
        Path file = Files.createTempFile("xls-editor-growth-initial-", ".xlsx");
        try {
            try (Workbook workbook = new XSSFWorkbook(); var out = Files.newOutputStream(file)) {
                Sheet small = workbook.createSheet("小表");
                small.createRow(0).createCell(0).setCellValue("保留原值");
                small.createRow(4).createCell(2).setCellFormula("1+2");
                Sheet large = workbook.createSheet("大表");
                large.createRow(129).createCell(29).setCellValue("尾部原值");
                workbook.write(out);
            }
            try (WorkbookService service = WorkbookService.open(file)) {
                WorkbookService.SheetInfo smallInfo = service.sheets().get(0);
                assertEquals(5, service.usedRows(0));
                assertEquals(3, service.usedColumns(0));
                SheetTableModel small = new SheetTableModel(service, smallInfo, false, ignored -> { });
                assertTrue(small.getRowCount() >= 100);
                assertTrue(small.getColumnCount() >= 26);
                assertTrue(small.getRowCount() > service.usedRows(0));
                assertTrue(small.getColumnCount() > service.usedColumns(0));
                assertEquals("保留原值", small.cell(0, 0).displayText());
                assertEquals(CellValue.Kind.EMPTY, small.cell(99, 25).kind());
                Sheet smallSheet = service.workbook().getSheetAt(0);
                assertEquals(4, smallSheet.getLastRowNum());
                assertNull(smallSheet.getRow(80), "reserved rows must not be materialized");
                assertEquals(2, service.workbook().getSheetAt(0).getRow(4).getLastCellNum() - 1);

                WorkbookService.SheetInfo largeInfo = service.sheets().get(1);
                assertEquals(130, service.usedRows(1));
                assertEquals(30, service.usedColumns(1));
                SheetTableModel large = new SheetTableModel(service, largeInfo, false, ignored -> { });
                assertTrue(large.getRowCount() > service.usedRows(1));
                assertTrue(large.getColumnCount() > service.usedColumns(1));
                assertEquals("尾部原值", large.cell(129, 29).displayText());
                assertNull(service.workbook().getSheetAt(1).getRow(160));
            }
        } finally {
            Files.deleteIfExists(file);
        }
    }

    @Test
    void ensureVisibleCellExpandsWithoutCreatingCellsOrResettingLayout() throws Exception {
        Path file = Files.createTempFile("xls-editor-growth-ensure-", ".xlsx");
        try {
            try (Workbook workbook = new XSSFWorkbook(); var out = Files.newOutputStream(file)) {
                Sheet sheet = workbook.createSheet("表");
                sheet.setColumnWidth(0, 40 * 256);
                sheet.setColumnWidth(1, 60 * 256);
                var row0 = sheet.createRow(0);
                row0.createCell(0).setCellValue("A1");
                sheet.createRow(2).createCell(0).setCellValue("row2");
                workbook.write(out);
            }
            try (WorkbookService service = WorkbookService.open(file)) {
                WorkbookService.SheetInfo info = service.sheets().get(0);
                SheetTableModel model = new SheetTableModel(service, info, false, ignored -> { });
                MergedCellTable table = new MergedCellTable(model);
                int oldRows = model.getRowCount();
                int oldColumns = model.getColumnCount();
                int width0 = table.getColumnModel().getColumn(0).getWidth();
                int width1 = table.getColumnModel().getColumn(1).getWidth();
                int height0 = table.getRowHeight(0);
                table.changeSelection(1, 1, false, false);
                assertEquals(1, table.getSelectedRow());
                assertEquals(1, table.getSelectedColumn());
                Sheet sheet = service.workbook().getSheetAt(0);
                int lastRow = sheet.getLastRowNum();

                assertTrue(table.ensureVisibleCell(160, 45));
                assertTrue(model.getRowCount() > 160);
                assertTrue(model.getColumnCount() > 45);
                assertTrue(model.getRowCount() > oldRows);
                assertTrue(model.getColumnCount() > oldColumns);
                assertEquals(model.getRowCount(), table.getRowCount());
                assertEquals(model.getColumnCount(), table.getColumnCount());
                assertEquals(width0, table.getColumnModel().getColumn(0).getWidth());
                assertEquals(width1, table.getColumnModel().getColumn(1).getWidth());
                assertEquals(height0, table.getRowHeight(0));
                assertEquals(1, table.getSelectedRow());
                assertEquals(1, table.getSelectedColumn());
                assertEquals("AT", table.getColumnName(45));
                assertEquals(model.columnWidthPx(45),
                        table.getColumnModel().getColumn(45).getWidth());
                assertEquals(lastRow, sheet.getLastRowNum());
                assertNull(sheet.getRow(160), "growth must not create physical rows");
                assertEquals("A1", model.cell(0, 0).displayText());
                assertEquals(CellValue.Kind.EMPTY, model.cell(160, 45).kind());

                int rowsAfter = model.getRowCount();
                int columnsAfter = model.getColumnCount();
                assertFalse(table.ensureVisibleCell(-1, 0));
                assertFalse(table.ensureVisibleCell(0, -1));
                assertFalse(table.ensureVisibleCell(service.maxRows(), 0));
                assertFalse(table.ensureVisibleCell(0, service.maxColumns()));
                assertEquals(rowsAfter, model.getRowCount());
                assertEquals(columnsAfter, model.getColumnCount());
            }
        } finally {
            Files.deleteIfExists(file);
        }
    }

    @Test
    void selectionNearEdgeGrowsProgressivelyAndRespectsFormatLimits() throws Exception {
        Path file = Files.createTempFile("xls-editor-growth-edge-", ".xlsx");
        try {
            try (Workbook workbook = new XSSFWorkbook(); var out = Files.newOutputStream(file)) {
                Sheet sheet = workbook.createSheet("表");
                sheet.setColumnWidth(0, 30 * 256);
                sheet.createRow(0).createCell(0).setCellValue("值");
                workbook.write(out);
            }
            try (WorkbookService service = WorkbookService.open(file)) {
                WorkbookService.SheetInfo info = service.sheets().get(0);
                SheetTableModel model = new SheetTableModel(service, info, false, ignored -> { });
                MergedCellTable table = new MergedCellTable(model);
                int oldRows = model.getRowCount();
                int oldColumns = model.getColumnCount();
                int width0 = table.getColumnModel().getColumn(0).getWidth();
                int height0 = table.getRowHeight(0);

                table.changeSelection(oldRows - 1, oldColumns - 1, false, false);
                assertTrue(model.getRowCount() > oldRows, "selection at the row edge should grow rows");
                assertTrue(model.getColumnCount() > oldColumns,
                        "selection at the column edge should grow columns");
                assertEquals(oldRows - 1, table.getSelectedRow());
                assertEquals(oldColumns - 1, table.getSelectedColumn());
                assertEquals(model.getRowCount(), table.getRowCount());
                assertEquals(model.getColumnCount(), table.getColumnCount());
                assertEquals(width0, table.getColumnModel().getColumn(0).getWidth());
                assertEquals(height0, table.getRowHeight(0));
                assertNull(service.workbook().getSheetAt(0).getRow(oldRows - 1));

                SheetTableModel limitModel = new SheetTableModel(service, info, false, ignored -> { });
                assertTrue(limitModel.ensureColumnCount(service.maxColumns() + 100));
                assertEquals(service.maxColumns(), limitModel.getColumnCount());
                assertFalse(limitModel.ensureColumnCount(service.maxColumns() + 100));
                assertTrue(limitModel.ensureRowCount(service.maxRows() + 100));
                assertEquals(service.maxRows(), limitModel.getRowCount());
                assertFalse(limitModel.ensureRowCount(service.maxRows() + 1));
            }
        } finally {
            Files.deleteIfExists(file);
        }
    }

    @Test
    void bottomFormulaOverflowPaintsRightAndPartialClipRepaintsBoundary() throws Exception {
        Path file = Files.createTempFile("xls-editor-growth-overflow-", ".xlsx");
        try {
            try (Workbook workbook = new XSSFWorkbook(); var out = Files.newOutputStream(file)) {
                Sheet sheet = workbook.createSheet("说明");
                sheet.setColumnWidth(1, 4 * 256);
                sheet.createRow(12).createCell(1).setCellValue("第二段");
                sheet.createRow(13).createCell(1).setCellValue("第一段");
                sheet.createRow(14).createCell(1).setCellFormula("B14 & B13");
                workbook.write(out);
            }
            try (WorkbookService service = WorkbookService.open(file)) {
                WorkbookService.SheetInfo info = service.sheets().get(0);
                SheetTableModel model = new SheetTableModel(service, info, false, ignored -> { });
                MergedCellTable table = new MergedCellTable(model);
                table.setSize(table.getPreferredSize());
                assertTrue(model.getColumnCount() > 2, "reserved columns must allow right-side overflow");
                int ownWidth = table.getColumnModel().getColumn(1).getWidth();
                assertTrue(table.overflowAvailableWidth(14, 1) > ownWidth);

                Rectangle b = table.getCellRect(14, 1, false);
                Rectangle c = table.getCellRect(14, 2, false);
                BufferedImage full = new BufferedImage(b.width + c.width, b.height,
                        BufferedImage.TYPE_INT_RGB);
                Graphics2D fullGraphics = full.createGraphics();
                try {
                    fullGraphics.translate(-b.x, -b.y);
                    table.paint(fullGraphics);
                } finally {
                    fullGraphics.dispose();
                }
                assertTrue(darkPixels(full, b.width, 0, c.width, b.height) > 0,
                        "B15 result must overflow into the blank column to its right");

                BufferedImage partial = new BufferedImage(c.width, b.height, BufferedImage.TYPE_INT_RGB);
                Graphics2D partialGraphics = partial.createGraphics();
                try {
                    partialGraphics.translate(-c.x, -b.y);
                    table.paint(partialGraphics);
                } finally {
                    partialGraphics.dispose();
                }
                assertTrue(darkPixels(partial, 0, 0, c.width, b.height) > 0,
                        "partial repaint of the overflow boundary must still draw the continuation");
            }
        } finally {
            Files.deleteIfExists(file);
        }
    }

    private static int darkPixels(BufferedImage image, int x, int y, int width, int height) {
        int count = 0;
        for (int yy = y + 3; yy < y + height - 3; yy++) {
            for (int xx = x + 1; xx < x + width - 1; xx++) {
                if ((image.getRGB(xx, yy) & 255) < 130) count++;
            }
        }
        return count;
    }
}
