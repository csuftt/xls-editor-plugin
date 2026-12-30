package com.csuftt.xlseditor;

import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Name;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;

import static org.junit.jupiter.api.Assertions.*;

class SheetManagementTest {
    @TempDir Path dir;

    private Path workbook(boolean xlsx, String... names) throws Exception {
        Path file = dir.resolve("sheet-management" + (xlsx ? ".xlsx" : ".xls"));
        try (Workbook wb = xlsx ? new XSSFWorkbook() : new HSSFWorkbook();
             OutputStream out = Files.newOutputStream(file)) {
            for (String name : names) {
                Sheet sheet = wb.createSheet(name);
                Row row = sheet.createRow(0);
                row.createCell(0).setCellValue(name + "-value");
            }
            wb.write(out);
        }
        return file;
    }

    private static void rewrite(Path file, java.util.function.Consumer<Workbook> action) throws Exception {
        Path temporary = file.resolveSibling(file.getFileName() + ".tmp");
        try (InputStream in = Files.newInputStream(file); Workbook wb = WorkbookFactory.create(in)) {
            action.accept(wb);
            try (OutputStream out = Files.newOutputStream(temporary)) {
                wb.write(out);
            }
        }
        try {
            Files.move(temporary, file, java.nio.file.StandardCopyOption.REPLACE_EXISTING);
        } finally {
            Files.deleteIfExists(temporary);
        }
    }

    @Test void createsUniqueSheetAndUndoRedoRoundTrips() throws Exception {
        for (boolean xlsx : new boolean[]{true, false}) {
            Path file = workbook(xlsx, "Sheet1");
            try (WorkbookService service = WorkbookService.open(file)) {
                EditHistory.Change change = service.createSheet();
                assertEquals(2, service.sheetCount());
                assertEquals("Sheet2", service.sheetName(1));
                assertEquals("Sheet1", service.sheetName(0));
                assertEquals("Sheet1-value", service.readCell(0, 0, 0).displayText());
                change.undo();
                assertEquals(1, service.sheetCount());
                assertEquals("Sheet1", service.sheetName(0));
                change.redo();
                assertEquals(2, service.sheetCount());
                assertEquals("Sheet2", service.sheetName(1));
                service.save();
            }
            try (InputStream in = Files.newInputStream(file); Workbook reopened = WorkbookFactory.create(in)) {
                assertEquals(2, reopened.getNumberOfSheets());
                assertEquals("Sheet1", reopened.getSheetName(0));
                assertEquals("Sheet2", reopened.getSheetName(1));
            }
        }
    }

    @Test void deleteSheetRestoresOnUndoAndRemovesOnRedo() throws Exception {
        for (boolean xlsx : new boolean[]{true, false}) {
            Path file = workbook(xlsx, "Keep", "Remove", "Tail");
            try (WorkbookService service = WorkbookService.open(file)) {
                EditHistory.Change change = service.deleteSheet(1);
                assertEquals(2, service.sheetCount());
                assertEquals("Keep", service.sheetName(0));
                assertEquals("Tail", service.sheetName(1));
                assertEquals("Tail-value", service.readCell(1, 0, 0).displayText());
                change.undo();
                assertEquals(3, service.sheetCount());
                assertEquals("Remove", service.sheetName(1));
                assertEquals("Remove-value", service.readCell(1, 0, 0).displayText());
                change.redo();
                assertEquals(2, service.sheetCount());
                assertEquals("Tail", service.sheetName(1));
                service.save();
            }
            try (InputStream in = Files.newInputStream(file); Workbook reopened = WorkbookFactory.create(in)) {
                assertEquals(2, reopened.getNumberOfSheets());
                assertEquals("Keep", reopened.getSheetName(0));
                assertEquals("Tail", reopened.getSheetName(1));
            }
        }
    }

    @Test void deleteSheetPreservesOtherSheetsAndAutoFilterMetadata() throws Exception {
        for (boolean xlsx : new boolean[]{true, false}) {
            Path keepFiltered = workbook(xlsx, "Filtered", "Other");
            rewrite(keepFiltered, wb -> wb.getSheet("Filtered")
                    .setAutoFilter(new org.apache.poi.ss.util.CellRangeAddress(0, 0, 0, 0)));
            try (WorkbookService service = WorkbookService.open(keepFiltered)) {
                service.deleteSheet(1);
                assertEquals(1, service.sheetCount());
                assertEquals("Filtered", service.sheetName(0));
                service.save();
            }
            try (InputStream in = Files.newInputStream(keepFiltered); Workbook reopened = WorkbookFactory.create(in)) {
                assertEquals(1, reopened.getNumberOfSheets());
                assertEquals("Filtered", reopened.getSheetName(0));
            }

            Path removeFiltered = workbook(xlsx, "Filtered", "Other");
            rewrite(removeFiltered, wb -> wb.getSheet("Filtered")
                    .setAutoFilter(new org.apache.poi.ss.util.CellRangeAddress(0, 0, 0, 0)));
            try (WorkbookService service = WorkbookService.open(removeFiltered)) {
                service.deleteSheet(0);
                assertEquals(1, service.sheetCount());
                assertEquals("Other", service.sheetName(0));
                service.save();
            }
            try (InputStream in = Files.newInputStream(removeFiltered); Workbook reopened = WorkbookFactory.create(in)) {
                assertEquals(1, reopened.getNumberOfSheets());
                assertEquals("Other", reopened.getSheetName(0));
            }
        }
    }

    @Test void deleteSheetRejectsLastVisibleAndCrossSheetReferences() throws Exception {
        for (boolean xlsx : new boolean[]{true, false}) {
            Path single = workbook(xlsx, "Only");
            try (WorkbookService service = WorkbookService.open(single)) {
                IOException last = assertThrows(IOException.class, () -> service.deleteSheet(0));
                assertTrue(last.getMessage().contains("最后一个"), last.getMessage());
            }

            Path hidden = workbook(xlsx, "Hidden", "Visible");
            rewrite(hidden, wb -> wb.setSheetHidden(0, true));
            try (WorkbookService service = WorkbookService.open(hidden)) {
                IOException visible = assertThrows(IOException.class, () -> service.deleteSheet(1));
                assertTrue(visible.getMessage().contains("可见"), visible.getMessage());
            }

            Path formulaFile = workbook(xlsx, "Data", "Other");
            rewrite(formulaFile, wb -> wb.getSheet("Other").getRow(0)
                    .createCell(1).setCellFormula("Data!A1+1"));
            try (WorkbookService service = WorkbookService.open(formulaFile)) {
                IOException referenced = assertThrows(IOException.class, () -> service.deleteSheet(0));
                assertTrue(referenced.getMessage().contains("引用"), referenced.getMessage());
            }

            Path nameFile = workbook(xlsx, "Data", "Other");
            rewrite(nameFile, wb -> {
                Name name = wb.createName();
                name.setNameName("DataRange");
                name.setRefersToFormula("Data!$A$1");
            });
            try (WorkbookService service = WorkbookService.open(nameFile)) {
                IOException named = assertThrows(IOException.class, () -> service.deleteSheet(0));
                assertTrue(named.getMessage().contains("定义名称"), named.getMessage());
            }
        }
    }
}
