package com.csuftt.xlseditor;

import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.VerticalAlignment;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.attribute.FileTime;
import java.time.LocalDateTime;
import java.util.List;

import static org.junit.jupiter.api.Assertions.*;

class WorkbookRoundTripTest {
    @Test
    void xlsxReadsAllSheetsMetadataAndEditsRoundTrip() throws Exception {
        Path file = Files.createTempFile("xls-editor-", ".xlsx");
        try {
            createWorkbook(new XSSFWorkbook(), file);
            assertWorkbookFlow(file);
        } finally {
            Files.deleteIfExists(file);
        }
    }

    @Test
    void legacyXlsReadsAndWritesWithFormattingRoundTrip() throws Exception {
        Path file = Files.createTempFile("xls-editor-", ".xls");
        try {
            createWorkbook(new HSSFWorkbook(), file);
            assertWorkbookFlow(file);
        } finally {
            Files.deleteIfExists(file);
        }
    }

    private static void assertWorkbookFlow(Path file) throws Exception {
        List<String> unmodifiedSheetSnapshot;
        List<String> firstLayoutSnapshot;
        try (WorkbookService service = WorkbookService.open(file)) {
            assertTrue(service.readOnlyReasons().isEmpty(), "fixture should be editable: "
                    + service.readOnlyReasons());
            assertEquals(3, service.sheetCount());
            assertEquals("第一张表", service.sheetName(0));
            assertEquals("第二张表", service.sheetName(1));
            assertTrue(service.isHidden(2));

            List<WorkbookService.SheetInfo> infos = service.sheets();
            assertEquals(3, infos.size());
            assertTrue(infos.get(0).rows() >= 5);
            assertTrue(infos.get(0).columns() >= 4);
            assertTrue(infos.get(0).frozenRows() >= 1, "freeze metadata should be read");

            assertEquals(1, service.mergedRanges(0).size());
            WorkbookService.MergedRange merged = service.mergedRanges(0).get(0);
            assertEquals(0, merged.firstRow());
            assertEquals(0, merged.firstColumn());
            assertEquals(0, merged.lastRow());
            assertEquals(2, merged.lastColumn());
            assertTrue(service.isMergedAnchor(0, 0, 0));
            assertTrue(service.isCoveredByMerge(0, 0, 1));

            CellValue title = service.readCell(0, 0, 0);
            assertEquals(CellValue.Kind.TEXT, title.kind());
            assertEquals("中文标题：示例资源", title.displayText());

            CellValue percent = service.readCell(0, 2, 1);
            assertEquals(CellValue.Kind.NUMBER, percent.kind());
            assertEquals("12.50%", percent.displayText());
            assertEquals("0.125", percent.editText());

            CellValue date = service.readCell(0, 2, 2);
            assertEquals(CellValue.Kind.DATE, date.kind());
            assertEquals("2026-12-29", date.displayText());
            assertEquals("2026-12-29", date.editText());

            CellValue formula = service.readCell(0, 3, 3);
            assertEquals(CellValue.Kind.FORMULA, formula.kind());
            assertEquals("5", formula.displayText());
            assertEquals("=B4+C4", formula.editText());
            assertEquals("B4+C4", formula.formula());

            CellValue blank = service.readCell(0, 4, 2);
            assertEquals(CellValue.Kind.EMPTY, blank.kind());
            assertEquals("", blank.displayText());

            CellStyleData style = service.styleAt(0, 0, 0);
            assertTrue(style.bold());
            assertTrue(style.wrapText());
            assertEquals(javax.swing.SwingConstants.CENTER, style.horizontalAlignment());
            assertNotNull(style.background(), "fill color should be available");
            assertEquals("0.00%", service.styleAt(0, 2, 1).numberFormat());
            assertTrue(service.rowHeightPx(0, 0) >= 40);
            assertTrue(service.columnWidthPx(0, 0) > 100);

            unmodifiedSheetSnapshot = snapshotSheet(service, 1);
            firstLayoutSnapshot = snapshotLayout(service, 0);

            service.apply(0, 1, 1, "修改后的长中文文本\n第二行");
            service.apply(0, 3, 1, "99");
            service.apply(0, 2, 1, "0.75");
            service.apply(0, 2, 2, "2026-12-31");
            service.apply(0, 4, 1, "=SUM(B4:C4)");
            service.apply(0, 4, 2, "");

            assertEquals("修改后的长中文文本\n第二行", service.readCell(0, 1, 1).displayText());
            assertEquals("99", service.readCell(0, 3, 1).editText());
            assertEquals("75.00%", service.readCell(0, 2, 1).displayText());
            assertEquals(CellValue.Kind.DATE, service.readCell(0, 2, 2).kind());
            assertEquals("2026-12-31", service.readCell(0, 2, 2).editText());
            CellValue changedFormula = service.readCell(0, 3, 3);
            assertEquals(CellValue.Kind.FORMULA, changedFormula.kind());
            assertEquals("102", changedFormula.displayText());
            assertEquals("B4+C4", changedFormula.formula());
            assertEquals("102", service.readCell(0, 4, 1).displayText());
            assertEquals(CellValue.Kind.EMPTY, service.readCell(0, 4, 2).kind());
            assertTrue(service.styleAt(0, 1, 1).wrapText(), "editing must keep cell style");

            service.save();
        }

        try (WorkbookService reopened = WorkbookService.open(file)) {
            assertEquals(3, reopened.sheetCount());
            assertEquals("修改后的长中文文本\n第二行", reopened.readCell(0, 1, 1).displayText());
            assertEquals("99", reopened.readCell(0, 3, 1).editText());
            assertEquals("75.00%", reopened.readCell(0, 2, 1).displayText());
            assertEquals("0.75", reopened.readCell(0, 2, 1).editText());
            assertEquals(CellValue.Kind.DATE, reopened.readCell(0, 2, 2).kind());
            assertEquals("2026-12-31", reopened.readCell(0, 2, 2).editText());
            CellValue formula = reopened.readCell(0, 3, 3);
            assertEquals(CellValue.Kind.FORMULA, formula.kind());
            assertEquals("102", formula.displayText());
            assertEquals("B4+C4", formula.formula());
            assertEquals("102", reopened.readCell(0, 4, 1).displayText());
            assertEquals(CellValue.Kind.EMPTY, reopened.readCell(0, 4, 2).kind());
            assertTrue(reopened.styleAt(0, 0, 0).bold());
            assertTrue(reopened.styleAt(0, 0, 0).wrapText());
            assertEquals("0.00%", reopened.styleAt(0, 2, 1).numberFormat());
            assertEquals(1, reopened.mergedRanges(0).size());
            assertEquals(firstLayoutSnapshot, snapshotLayout(reopened, 0));
            assertEquals(unmodifiedSheetSnapshot, snapshotSheet(reopened, 1));
            assertEquals("隐藏内容", reopened.readCell(2, 0, 0).displayText());
        }
    }

    @Test
    void inlineStringCellsDoNotKeepStaleContentAfterEditing() throws Exception {
        Path file = Files.createTempFile("xls-editor-inline-", ".xlsx");
        try {
            try (Workbook wb = new XSSFWorkbook(); var out = Files.newOutputStream(file)) {
                Sheet sheet = wb.createSheet("内联");
                var cell = (org.apache.poi.xssf.usermodel.XSSFCell) sheet.createRow(0).createCell(0);
                var ct = cell.getCTCell();
                var rich = org.openxmlformats.schemas.spreadsheetml.x2006.main.CTRst.Factory.newInstance();
                rich.setT("内联旧值");
                ct.setIs(rich);
                ct.setT(org.openxmlformats.schemas.spreadsheetml.x2006.main.STCellType.INLINE_STR);
                wb.write(out);
            }
            try (WorkbookService service = WorkbookService.open(file)) {
                assertEquals("内联旧值", service.readCell(0, 0, 0).displayText());
                service.apply(0, 0, 0, "新值中文");
                assertEquals("新值中文", service.readCell(0, 0, 0).displayText());
                service.apply(0, 0, 0, "123");
                assertEquals(CellValue.Kind.NUMBER, service.readCell(0, 0, 0).kind());
                assertEquals("123", service.readCell(0, 0, 0).editText());
                service.apply(0, 0, 0, "新值中文2");
                assertEquals("新值中文2", service.readCell(0, 0, 0).displayText());
                service.save();
            }
            try (WorkbookService reopened = WorkbookService.open(file)) {
                assertEquals("新值中文2", reopened.readCell(0, 0, 0).displayText());
            }
            try (java.util.zip.ZipFile zip = new java.util.zip.ZipFile(file.toFile())) {
                var entry = zip.getEntry("xl/worksheets/sheet1.xml");
                assertNotNull(entry);
                String xml;
                try (var in = zip.getInputStream(entry)) {
                    xml = new String(in.readAllBytes(), java.nio.charset.StandardCharsets.UTF_8);
                }
                assertFalse(xml.contains("内联旧值"), "old inlineStr must not survive an edit");
            }
        } finally {
            Files.deleteIfExists(file);
        }
    }

    @Test
    void invalidFormulaKeepsPreviousCellValue() throws Exception {
        Path file = Files.createTempFile("xls-editor-formula-", ".xlsx");
        try {
            createWorkbook(new XSSFWorkbook(), file);
            try (WorkbookService service = WorkbookService.open(file)) {
                CellValue before = service.readCell(0, 3, 3);
                assertThrows(IllegalArgumentException.class, () -> service.apply(0, 3, 3, "="));
                assertEquals(before, service.readCell(0, 3, 3));
                assertThrows(IllegalArgumentException.class,
                        () -> service.apply(0, 3, 3, "=SUM("));
                assertEquals(before, service.readCell(0, 3, 3));
            }
        } finally {
            Files.deleteIfExists(file);
        }
    }

    @Test
    void externalModificationAndUnsupportedFeaturesAreNotSilentlyOverwritten() throws Exception {
        Path file = Files.createTempFile("xls-editor-conflict-", ".xlsx");
        try {
            createWorkbook(new XSSFWorkbook(), file);
            try (WorkbookService service = WorkbookService.open(file)) {
                service.apply(0, 1, 1, "本地修改");
                byte[] before = Files.readAllBytes(file);
                Files.setLastModifiedTime(file, FileTime.fromMillis(
                        Files.getLastModifiedTime(file).toMillis() + 5000));
                assertThrows(WorkbookService.ExternalModificationException.class, service::save);
                assertArrayEquals(before, Files.readAllBytes(file));
                assertEquals("本地修改", service.readCell(0, 1, 1).displayText());
                service.reload();
                assertNotEquals("本地修改", service.readCell(0, 1, 1).editText());
            }
        } finally {
            Files.deleteIfExists(file);
        }

        Path unsupported = Files.createTempFile("xls-editor-unsupported-", ".xlsx");
        try {
            try (Workbook wb = new XSSFWorkbook(); var out = Files.newOutputStream(unsupported)) {
                Sheet sheet = wb.createSheet("表");
                Cell cell = sheet.createRow(0).createCell(0);
                cell.setCellValue("链接");
                var hyperlink = wb.getCreationHelper().createHyperlink(
                        org.apache.poi.common.usermodel.HyperlinkType.URL);
                hyperlink.setAddress("https://example.com");
                cell.setHyperlink(hyperlink);
                wb.write(out);
            }
            try (WorkbookService service = WorkbookService.open(unsupported)) {
                assertFalse(service.readOnlyReasons().isEmpty());
                assertTrue(service.readOnlyReasons().contains("超链接"));
                assertThrows(IOException.class, service::save);
            }
        } finally {
            Files.deleteIfExists(unsupported);
        }
    }

    @Test
    void wrapTextTogglePreservesFormattingInheritanceAndRoundTrips() throws Exception {
        for (boolean xlsx : new boolean[]{true, false}) {
            Path file = Files.createTempFile("xls-editor-wrap-", xlsx ? ".xlsx" : ".xls");
            try {
                try (Workbook wb = xlsx ? new XSSFWorkbook() : new HSSFWorkbook();
                     var out = Files.newOutputStream(file)) {
                    Sheet sheet = wb.createSheet("换行");
                    Font font = wb.createFont();
                    font.setFontName("Microsoft YaHei");
                    font.setFontHeightInPoints((short) 13);
                    font.setBold(true);
                    CellStyle rich = wb.createCellStyle();
                    rich.setFont(font);
                    rich.setWrapText(false);
                    rich.setFillForegroundColor(IndexedColors.YELLOW.getIndex());
                    rich.setFillPattern(FillPatternType.SOLID_FOREGROUND);
                    rich.setAlignment(HorizontalAlignment.CENTER);
                    rich.setVerticalAlignment(VerticalAlignment.CENTER);
                    rich.setBorderBottom(BorderStyle.THIN);
                    rich.setDataFormat(wb.createDataFormat().getFormat("0.00"));

                    Font rowFont = wb.createFont();
                    rowFont.setItalic(true);
                    CellStyle rowStyle = wb.createCellStyle();
                    rowStyle.setFont(rowFont);
                    rowStyle.setWrapText(false);
                    rowStyle.setFillForegroundColor(IndexedColors.BLUE.getIndex());
                    rowStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);

                    CellStyle columnStyle = wb.createCellStyle();
                    columnStyle.setWrapText(true);
                    columnStyle.setFillForegroundColor(IndexedColors.LIGHT_GREEN.getIndex());
                    columnStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);
                    sheet.setDefaultColumnStyle(2, columnStyle);

                    Row row0 = sheet.createRow(0);
                    Cell richCell = row0.createCell(0);
                    richCell.setCellValue(12.5);
                    richCell.setCellStyle(rich);
                    row0.createCell(1).setCellValue("保持原样");
                    Row row1 = sheet.createRow(1);
                    row1.setRowStyle(rowStyle);
                    wb.write(out);
                }

                try (WorkbookService service = WorkbookService.open(file)) {
                    CellStyleData richBefore = service.styleAt(0, 0, 0);
                    assertFalse(richBefore.wrapText());
                    CellStyleData rowBefore = service.styleAt(0, 1, 0);
                    assertFalse(rowBefore.wrapText());
                    assertTrue(rowBefore.italic());
                    CellStyleData columnBefore = service.styleAt(0, 0, 2);
                    assertTrue(columnBefore.wrapText());
                    assertFalse(service.allWrapText(0, new int[]{0, 1}, new int[]{0}));
                    assertTrue(service.allWrapText(0, new int[]{0}, new int[]{2}));

                    List<WorkbookService.CellWrapState> old =
                            service.changeWrapText(0, new int[]{0, 1, 2}, new int[]{0}, true);
                    assertEquals(3, old.size());
                    assertTrue(old.stream().noneMatch(WorkbookService.CellWrapState::wrapText));
                    assertTrue(service.allWrapText(0, new int[]{0, 1, 2}, new int[]{0}),
                            () -> "xlsx=" + xlsx + " cells=" + service.styleAt(0, 0, 0).wrapText()
                                    + "," + service.styleAt(0, 1, 0).wrapText()
                                    + "," + service.styleAt(0, 2, 0).wrapText());
                    CellStyleData richAfter = service.styleAt(0, 0, 0);
                    assertTrue(richAfter.wrapText());
                    assertEquals(richBefore.fontName(), richAfter.fontName());
                    assertEquals(richBefore.fontSizePt(), richAfter.fontSizePt());
                    assertEquals(richBefore.bold(), richAfter.bold());
                    assertEquals(richBefore.background(), richAfter.background());
                    assertEquals(richBefore.horizontalAlignment(), richAfter.horizontalAlignment());
                    assertEquals(richBefore.verticalAlignment(), richAfter.verticalAlignment());
                    assertEquals(richBefore.borders(), richAfter.borders());
                    assertEquals(richBefore.numberFormat(), richAfter.numberFormat());
                    CellStyleData rowAfter = service.styleAt(0, 1, 0);
                    assertTrue(rowAfter.wrapText());
                    assertTrue(rowAfter.italic());
                    assertEquals(rowBefore.background(), rowAfter.background());
                    assertFalse(service.styleAt(0, 1, 1).wrapText(),
                            "row style must not be mutated by one cell override");

                    List<WorkbookService.CellWrapState> columnOld =
                            service.changeWrapText(0, new int[]{0}, new int[]{2}, false);
                    assertEquals(List.of(new WorkbookService.CellWrapState(0, 2, true)), columnOld);
                    CellStyleData columnCellAfter = service.styleAt(0, 0, 2);
                    assertFalse(columnCellAfter.wrapText());
                    assertEquals(columnBefore.background(), columnCellAfter.background());
                    assertTrue(service.styleAt(0, 3, 2).wrapText(),
                            "column style must remain wrap-enabled for other cells");

                    service.applyWrapTextStates(0, old);
                    assertFalse(service.styleAt(0, 0, 0).wrapText());
                    assertFalse(service.styleAt(0, 1, 0).wrapText());
                    assertFalse(service.styleAt(0, 2, 0).wrapText());
                    assertTrue(service.styleAt(0, 1, 0).italic());
                    service.applyWrapTextStates(0, List.of(
                            new WorkbookService.CellWrapState(0, 0, true),
                            new WorkbookService.CellWrapState(1, 0, true)));
                    assertTrue(service.styleAt(0, 0, 0).wrapText());
                    assertTrue(service.styleAt(0, 1, 0).wrapText());
                    service.save();
                }

                try (WorkbookService reopened = WorkbookService.open(file)) {
                    assertTrue(reopened.styleAt(0, 0, 0).wrapText());
                    assertTrue(reopened.styleAt(0, 1, 0).wrapText());
                    assertTrue(reopened.styleAt(0, 1, 0).italic());
                    assertFalse(reopened.styleAt(0, 0, 2).wrapText());
                    assertEquals(12.5, Double.parseDouble(reopened.readCell(0, 0, 0).rawValue()));
                }
            } finally {
                Files.deleteIfExists(file);
            }
        }
    }

    private static List<String> snapshotSheet(WorkbookService service, int sheetIndex) {
        List<String> result = new java.util.ArrayList<>();
        WorkbookService.SheetInfo info = service.sheets().get(sheetIndex);
        result.add("sheet:" + info.name() + ":" + info.hidden() + ":" + info.rows() + ":" + info.columns());
        for (WorkbookService.MergedRange range : service.mergedRanges(sheetIndex)) {
            result.add("merge:" + range);
        }
        for (int c = 0; c < info.columns(); c++) {
            result.add("width:" + c + ":" + service.columnWidthPx(sheetIndex, c));
        }
        for (int r = 0; r < info.rows(); r++) {
            result.add("height:" + r + ":" + service.rowHeightPx(sheetIndex, r));
            for (int c = 0; c < info.columns(); c++) {
                CellValue value = service.readCell(sheetIndex, r, c);
                CellStyleData style = service.styleAt(sheetIndex, r, c);
                result.add("cell:" + r + "," + c + ":" + value.kind() + ":" + value.displayText()
                        + ":" + value.editText() + ":" + value.formula() + ":" + value.numberFormat()
                        + ":" + style.bold() + ":" + style.wrapText() + ":" + style.background());
            }
        }
        return result;
    }

    private static List<String> snapshotLayout(WorkbookService service, int sheetIndex) {
        List<String> result = new java.util.ArrayList<>();
        WorkbookService.SheetInfo info = service.sheets().get(sheetIndex);
        result.add("sheet:" + info.name());
        for (WorkbookService.MergedRange range : service.mergedRanges(sheetIndex)) {
            result.add("merge:" + range);
        }
        for (int c = 0; c < info.columns(); c++) {
            result.add("width:" + c + ":" + service.columnWidthPx(sheetIndex, c));
        }
        for (int r = 0; r < info.rows(); r++) {
            result.add("height:" + r + ":" + service.rowHeightPx(sheetIndex, r));
        }
        return result;
    }

    private static void createWorkbook(Workbook workbook, Path file) throws Exception {
        try (workbook) {
            CellStyle header = workbook.createCellStyle();
            Font headerFont = workbook.createFont();
            headerFont.setFontName("Microsoft YaHei");
            headerFont.setFontHeightInPoints((short) 12);
            headerFont.setBold(true);
            header.setFont(headerFont);
            header.setAlignment(HorizontalAlignment.CENTER);
            header.setVerticalAlignment(VerticalAlignment.CENTER);
            header.setWrapText(true);
            header.setFillForegroundColor(IndexedColors.LIGHT_YELLOW.getIndex());
            header.setFillPattern(FillPatternType.SOLID_FOREGROUND);
            header.setBorderBottom(BorderStyle.THIN);

            CellStyle wrapped = workbook.createCellStyle();
            wrapped.setWrapText(true);
            wrapped.setVerticalAlignment(VerticalAlignment.CENTER);
            wrapped.setBorderBottom(BorderStyle.THIN);

            CellStyle percent = workbook.createCellStyle();
            percent.setDataFormat(workbook.createDataFormat().getFormat("0.00%"));

            CellStyle date = workbook.createCellStyle();
            date.setDataFormat(workbook.createDataFormat().getFormat("yyyy-mm-dd"));

            Sheet first = workbook.createSheet("第一张表");
            first.setColumnWidth(0, 30 * 256);
            first.setColumnWidth(1, 45 * 256);
            first.setColumnWidth(2, 18 * 256);
            first.setColumnWidth(3, 25 * 256);
            Row row0 = first.createRow(0);
            row0.setHeightInPoints(32);
            Cell title = row0.createCell(0);
            title.setCellValue("中文标题：示例资源");
            title.setCellStyle(header);
            first.addMergedRegion(new CellRangeAddress(0, 0, 0, 2));
            first.createFreezePane(1, 1);

            Row row1 = first.createRow(1);
            row1.setHeightInPoints(54);
            row1.createCell(0).setCellValue("类型示例");
            Cell longText = row1.createCell(1);
            longText.setCellValue("这是一段很长的中文说明，用来测试自动换行、完整值展示和样式保留。");
            longText.setCellStyle(wrapped);
            row1.createCell(2).setBlank();

            Row row2 = first.createRow(2);
            row2.createCell(0).setCellValue("数字/日期/布尔");
            Cell percentCell = row2.createCell(1);
            percentCell.setCellValue(0.125);
            percentCell.setCellStyle(percent);
            Cell dateCell = row2.createCell(2);
            dateCell.setCellValue(LocalDateTime.of(2026, 12, 29, 0, 0));
            dateCell.setCellStyle(date);
            row2.createCell(3).setCellValue(true);

            Row row3 = first.createRow(3);
            row3.createCell(0).setCellValue("公式");
            row3.createCell(1).setCellValue(2);
            row3.createCell(2).setCellValue(3);
            row3.createCell(3).setCellFormula("B4+C4");

            Row row4 = first.createRow(4);
            row4.createCell(0).setCellValue("空值与公式");
            row4.createCell(1).setCellValue(1);
            row4.createCell(2).setBlank();
            row4.createCell(3).setCellFormula("SUM(B4:C4)");

            Sheet second = workbook.createSheet("第二张表");
            second.setColumnWidth(0, 20 * 256);
            second.setColumnWidth(1, 30 * 256);
            second.createRow(0).setHeightInPoints(28);
            Cell merged = second.createRow(0).createCell(0);
            merged.setCellValue("未修改的合并区域");
            merged.setCellStyle(wrapped);
            second.addMergedRegion(new CellRangeAddress(0, 1, 0, 1));
            second.createRow(2).createCell(0).setCellValue("保留值");
            second.getRow(2).createCell(1).setCellFormula("1+2");
            second.createRow(3).createCell(0).setCellValue("中文");
            second.getRow(3).createCell(1).setCellValue(false);

            Sheet hidden = workbook.createSheet("隐藏表");
            hidden.createRow(0).createCell(0).setCellValue("隐藏内容");
            workbook.setSheetHidden(2, true);

            try (var output = Files.newOutputStream(file)) {
                workbook.write(output);
            }
        }
    }
}
