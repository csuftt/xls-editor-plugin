package com.csuftt.xlseditor;

import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import java.nio.file.Files;
import java.nio.file.Path;

import static org.junit.jupiter.api.Assertions.*;

class FormulaRefreshTest {
    @TempDir Path dir;

    @Test void unsupportedFunctionUsesSavedResultOrExplicitWarning() throws Exception {
        Path file = dir.resolve("cached.xlsx");
        try (var wb = new XSSFWorkbook(); var out = Files.newOutputStream(file)) {
            var row = wb.createSheet().createRow(0);
            var cached = row.createCell(0);
            cached.setCellFormula("_xlfn.UNKNOWNFUNC(42)");
            cached.setCellValue("上次计算结果");
            row.createCell(1).setCellFormula("_xlfn.UNKNOWNFUNC(43)");
            wb.write(out);
        }
        try (var service = WorkbookService.open(file)) {
            var value = service.readCell(0, 0, 0);
            assertEquals("上次计算结果", value.displayText());
            assertEquals("=_xlfn.UNKNOWNFUNC(42)", value.editText());
            assertTrue(service.readCell(0, 0, 1).displayText().contains("无法计算"));
        }
    }

    @Test void insertBothAxesOnWpsCopyAndVerifyReopenedResult() throws Exception {
        String path = System.getenv("XLS_EDITOR_B15_COPY");
        Path file = dir.resolve("structure.xlsx");
        if (path != null) {
            Files.copy(Path.of(path), file);
        } else {
            try (var wb = new XSSFWorkbook(); var out = Files.newOutputStream(file)) {
                var sheet = wb.createSheet();
                sheet.createRow(12).createCell(1).setCellValue("甲");
                sheet.createRow(13).createCell(1).setCellValue("乙");
                sheet.createRow(14).createCell(1).setCellFormula("B14 & B13");
                wb.write(out);
            }
        }
        try (var source = WorkbookService.open(file); var edit = WorkbookService.open(file)) {
            edit.changeStructure(0, true, 13, 1, true);
            edit.changeStructure(0, false, 1, 1, true);
            edit.save();
            try (var reopened = WorkbookService.open(file)) {
                var formula = reopened.readCell(0, 15, 2);
                assertEquals("=C15&C13", formula.editText().replace(" ", ""));
                assertTrue(source.readCell(0, 14, 1).displayText().equals(formula.displayText()));
                assertEquals(source.rowHeightPx(0, 13), reopened.rowHeightPx(0, 14));
                assertEquals(source.columnWidthPx(0, 1), reopened.columnWidthPx(0, 2));
                assertEquals(source.styleAt(0, 13, 1), reopened.styleAt(0, 14, 2));
                for (int i = 1; i < source.sheetCount(); i++) {
                    assertEquals(source.mergedRanges(i), reopened.mergedRanges(i));
                    assertEquals(source.sheets().get(i), reopened.sheets().get(i));
                }
            }
        }
    }

    @Test void formulaInNewRowSurvivesRefreshAndStructuralUndo() throws Exception {
        for (boolean xls : new boolean[]{true, false}) {
            Path file = dir.resolve(xls ? "external.xls" : "external.xlsx");
            try (Workbook wb = xls ? new HSSFWorkbook() : new XSSFWorkbook(); var out = Files.newOutputStream(file)) {
                var sheet = wb.createSheet("说明");
                sheet.createRow(12).createCell(1).setCellValue("甲");
                sheet.createRow(13).createCell(1).setCellValue("乙");
                wb.write(out);
            }
            try (var service = WorkbookService.open(file)) {
                assertEquals(14, service.usedRows(0));
                try (var external = WorkbookService.open(file)) {
                    external.apply(0, 14, 1, "=B14 & B13");
                    external.save();
                }
                assertTrue(service.changedOnDisk());
                service.reload();
                assertEquals(15, service.usedRows(0));
                assertEquals("乙甲", service.readCell(0, 14, 1).displayText());
                var change = service.changeStructure(0, true, 13, 1, true);
                assertEquals("乙甲", service.readCell(0, 15, 1).displayText());
                change.undo();
                assertEquals("乙甲", service.readCell(0, 14, 1).displayText());
                change.redo();
                service.apply(0, 14, 1, "新");
                service.save();
            }
            try (var input = Files.newInputStream(file); var wb = WorkbookFactory.create(input)) {
                var result = wb.getSheetAt(0).getRow(15).getCell(1);
                assertEquals("B15&B13", result.getCellFormula().replace(" ", ""));
                assertEquals("新甲", result.getStringCellValue());
            }
        }
    }
}
