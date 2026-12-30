package com.csuftt.xlseditor;

import org.apache.poi.hssf.record.AutoFilterInfoRecord;
import org.apache.poi.hssf.usermodel.HSSFClientAnchor;
import org.apache.poi.hssf.usermodel.HSSFPatriarch;
import org.apache.poi.hssf.usermodel.HSSFShape;
import org.apache.poi.hssf.usermodel.HSSFSheet;
import org.apache.poi.hssf.usermodel.HSSFSimpleShape;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Name;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.xmlbeans.XmlCursor;
import org.junit.jupiter.api.Test;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTAutoFilter;

import java.io.InputStream;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.List;
import java.util.function.Consumer;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

class SheetStructureTest {
    @Test
    void insertsRowsInXlsxAndXlsPreservingValuesFormulasMergesAndLayout() throws Exception {
        for (boolean xlsx : new boolean[]{true, false}) {
            Workbook workbook = newWorkbook(xlsx);
            Sheet data = workbook.createSheet("数据");
            Sheet other = workbook.createSheet("汇总");
            for (int r = 0; r < 5; r++) {
                Row row = data.createRow(r);
                row.createCell(0).setCellValue(r + 1);
            }
            data.getRow(1).createCell(1).setCellValue("保留文本");
            data.getRow(4).createCell(3).setCellValue(123.45);

            CellStyle red = workbook.createCellStyle();
            red.setFillForegroundColor(IndexedColors.RED.getIndex());
            red.setFillPattern(FillPatternType.SOLID_FOREGROUND);
            data.getRow(1).getCell(0).setCellStyle(red);
            data.getRow(1).setHeightInPoints(33f);
            data.getRow(1).setZeroHeight(true);
            CellStyle rowStyle = workbook.createCellStyle();
            rowStyle.setFillForegroundColor(IndexedColors.BLUE.getIndex());
            rowStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);
            data.getRow(1).setRowStyle(rowStyle);

            data.setColumnWidth(1, 5000);
            data.setColumnHidden(1, true);
            data.setColumnWidth(3, 7000);
            data.addMergedRegion(new CellRangeAddress(1, 2, 1, 2));
            data.addMergedRegion(new CellRangeAddress(3, 4, 3, 3));

            data.getRow(0).createCell(4).setCellFormula("SUM(A1:A5)+A3+汇总!A1");
            other.createRow(0).createCell(0).setCellFormula("数据!A3+SUM(数据!A2:A5)");

            SheetStructure.change(workbook, 0, true, 1, 2, true);

            assertWorkbookRoundTrip(workbook, xlsx, reopened -> {
                Sheet d = reopened.getSheetAt(0);
                Sheet o = reopened.getSheetAt(1);
                assertEquals(1.0, d.getRow(0).getCell(0).getNumericCellValue(), 0.0);
                assertEquals(2.0, d.getRow(3).getCell(0).getNumericCellValue(), 0.0);
                assertEquals("保留文本", d.getRow(3).getCell(1).getStringCellValue());
                assertEquals(3.0, d.getRow(4).getCell(0).getNumericCellValue(), 0.0);
                assertEquals(4.0, d.getRow(5).getCell(0).getNumericCellValue(), 0.0);
                assertEquals(5.0, d.getRow(6).getCell(0).getNumericCellValue(), 0.0);
                assertEquals(123.45, d.getRow(6).getCell(3).getNumericCellValue(), 0.0);
                assertNull(d.getRow(1));
                assertNull(d.getRow(2));

                assertEquals(33f, d.getRow(3).getHeightInPoints(), 0.05f);
                assertTrue(d.getRow(3).getZeroHeight());
                assertFalse(d.getRow(4).getZeroHeight());
                assertNotNull(d.getRow(3).getRowStyle());
                assertEquals(IndexedColors.BLUE.getIndex(),
                        d.getRow(3).getRowStyle().getFillForegroundColor());
                assertEquals(IndexedColors.RED.getIndex(),
                        d.getRow(3).getCell(0).getCellStyle().getFillForegroundColor());

                assertEquals(5000, d.getColumnWidth(1));
                assertTrue(d.isColumnHidden(1));
                assertEquals(7000, d.getColumnWidth(3));

                assertEquals("SUM(A1:A7)+A5+汇总!A1", d.getRow(0).getCell(4).getCellFormula());
                assertEquals("数据!A5+SUM(数据!A4:A7)", o.getRow(0).getCell(0).getCellFormula());

                assertEquals(2, d.getNumMergedRegions());
                assertTrue(d.getMergedRegions().contains(new CellRangeAddress(3, 4, 1, 2)));
                assertTrue(d.getMergedRegions().contains(new CellRangeAddress(5, 6, 3, 3)));
            });
        }
    }

    @Test
    void deletesRowsInXlsxAndXlsWithRefErrorsShrinkingRangesAndMerges() throws Exception {
        for (boolean xlsx : new boolean[]{true, false}) {
            Workbook workbook = newWorkbook(xlsx);
            Sheet data = workbook.createSheet("数据");
            Sheet other = workbook.createSheet("汇总");
            for (int r = 0; r < 6; r++) {
                Row row = data.createRow(r);
                row.createCell(0).setCellValue(r + 1);
            }
            Row header = data.getRow(0);
            header.createCell(1).setCellFormula("SUM(A1:A6)+A3+A4+SUM(A5:A6)");
            data.getRow(2).createCell(2).setCellFormula("A1");
            other.createRow(0).createCell(0).setCellFormula("数据!A3+数据!A5+SUM(数据!A1:A6)");

            data.getRow(4).setHeightInPoints(40f);
            data.getRow(4).setZeroHeight(true);
            data.addMergedRegion(new CellRangeAddress(1, 3, 2, 3));
            data.addMergedRegion(new CellRangeAddress(4, 5, 2, 3));
            data.addMergedRegion(new CellRangeAddress(2, 3, 5, 6));
            data.setColumnWidth(1, 6000);
            data.setColumnHidden(1, true);

            SheetStructure.change(workbook, 0, true, 2, 2, false);

            assertWorkbookRoundTrip(workbook, xlsx, reopened -> {
                Sheet d = reopened.getSheetAt(0);
                Sheet o = reopened.getSheetAt(1);
                assertEquals(1.0, d.getRow(0).getCell(0).getNumericCellValue(), 0.0);
                assertEquals(2.0, d.getRow(1).getCell(0).getNumericCellValue(), 0.0);
                assertEquals(5.0, d.getRow(2).getCell(0).getNumericCellValue(), 0.0);
                assertEquals(6.0, d.getRow(3).getCell(0).getNumericCellValue(), 0.0);
                assertNull(d.getRow(4));
                assertNull(d.getRow(5));
                assertNull(d.getRow(2).getCell(2));

                String formula = d.getRow(0).getCell(1).getCellFormula();
                assertTrue(formula.contains("SUM(A1:A4)"), formula);
                assertTrue(formula.contains("#REF!+"), formula);
                assertTrue(formula.contains("SUM(A3:A4)"), formula);
                assertEquals(2, countOccurrences(formula, "#REF!"), formula);

                String cross = o.getRow(0).getCell(0).getCellFormula();
                assertTrue(cross.contains("#REF!"), cross);
                assertTrue(cross.contains("数据!A3"), cross);
                assertTrue(cross.contains("SUM(数据!A1:A4)"), cross);

                assertEquals(40f, d.getRow(2).getHeightInPoints(), 0.05f);
                assertTrue(d.getRow(2).getZeroHeight());
                assertFalse(d.getRow(1).getZeroHeight());

                assertEquals(2, d.getNumMergedRegions());
                assertTrue(d.getMergedRegions().contains(new CellRangeAddress(1, 1, 2, 3)));
                assertTrue(d.getMergedRegions().contains(new CellRangeAddress(2, 3, 2, 3)));

                assertEquals(6000, d.getColumnWidth(1));
                assertTrue(d.isColumnHidden(1));
            });
        }
    }

    @Test
    void insertsColumnsInXlsxAndXlsPreservingFormulasWidthsHiddenAndMerges() throws Exception {
        for (boolean xlsx : new boolean[]{true, false}) {
            Workbook workbook = newWorkbook(xlsx);
            Sheet data = workbook.createSheet("数据");
            Sheet other = workbook.createSheet("汇总");
            Row row0 = data.createRow(0);
            Row row1 = data.createRow(1);
            for (int c = 0; c < 6; c++) {
                row0.createCell(c).setCellValue(c + 1);
                row1.createCell(c).setCellValue(100 + c);
            }
            Row row3 = data.createRow(3);
            row3.createCell(1).setCellValue(99);
            row3.createCell(4).setCellValue(44);

            data.setColumnWidth(1, 5000);
            data.setColumnHidden(1, true);
            CellStyle columnStyle = workbook.createCellStyle();
            columnStyle.setFillForegroundColor(IndexedColors.YELLOW.getIndex());
            columnStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);
            data.setDefaultColumnStyle(1, columnStyle);
            data.setColumnWidth(3, 7000);
            data.addMergedRegion(new CellRangeAddress(1, 2, 1, 2));
            data.addMergedRegion(new CellRangeAddress(0, 0, 5, 6));
            row0.createCell(7).setCellFormula("C1+SUM(A1:F1)+E1+汇总!A1");
            other.createRow(0).createCell(0).setCellFormula("数据!C1+数据!E1+SUM(数据!B1:E1)");

            SheetStructure.change(workbook, 0, false, 1, 2, true);

            assertWorkbookRoundTrip(workbook, xlsx, reopened -> {
                Sheet d = reopened.getSheetAt(0);
                Sheet o = reopened.getSheetAt(1);
                assertEquals(1.0, d.getRow(0).getCell(0).getNumericCellValue(), 0.0);
                assertNull(d.getRow(0).getCell(1));
                assertNull(d.getRow(0).getCell(2));
                assertEquals(2.0, d.getRow(0).getCell(3).getNumericCellValue(), 0.0);
                assertEquals(6.0, d.getRow(0).getCell(7).getNumericCellValue(), 0.0);
                assertEquals(101.0, d.getRow(1).getCell(3).getNumericCellValue(), 0.0);
                assertEquals(99.0, d.getRow(3).getCell(3).getNumericCellValue(), 0.0);
                assertEquals(44.0, d.getRow(3).getCell(6).getNumericCellValue(), 0.0);

                assertEquals("E1+SUM(A1:H1)+G1+汇总!A1", d.getRow(0).getCell(9).getCellFormula());
                assertEquals("数据!E1+数据!G1+SUM(数据!D1:G1)", o.getRow(0).getCell(0).getCellFormula());

                assertEquals(5000, d.getColumnWidth(3));
                assertTrue(d.isColumnHidden(3));
                assertNotNull(d.getColumnStyle(3));
                assertEquals(IndexedColors.YELLOW.getIndex(),
                        d.getColumnStyle(3).getFillForegroundColor());
                assertEquals(7000, d.getColumnWidth(5));
                assertFalse(d.isColumnHidden(1));
                assertTrue(d.getMergedRegions().contains(new CellRangeAddress(1, 2, 3, 4)));
                assertTrue(d.getMergedRegions().contains(new CellRangeAddress(0, 0, 7, 8)));
            });
        }
    }

    @Test
    void expandsMergedRegionsWhenInsertingInsideThem() throws Exception {
        for (boolean xlsx : new boolean[]{true, false}) {
            Workbook workbook = newWorkbook(xlsx);
            Sheet sheet = workbook.createSheet("S");
            sheet.createRow(0).createCell(0).setCellValue("x");
            sheet.addMergedRegion(new CellRangeAddress(0, 2, 0, 1));
            sheet.addMergedRegion(new CellRangeAddress(1, 2, 3, 4));

            SheetStructure.change(workbook, 0, true, 1, 2, true);
            SheetStructure.change(workbook, 0, false, 1, 1, true);

            assertWorkbookRoundTrip(workbook, xlsx, reopened -> {
                Sheet s = reopened.getSheetAt(0);
                assertEquals(2, s.getNumMergedRegions());
                assertTrue(s.getMergedRegions().contains(new CellRangeAddress(0, 4, 0, 2)),
                        s.getMergedRegions().toString());
                assertTrue(s.getMergedRegions().contains(new CellRangeAddress(3, 4, 4, 5)),
                        s.getMergedRegions().toString());
            });
        }
    }

    @Test
    void deletesColumnsInXlsxAndXlsWithRefErrorsAndShrinkingRanges() throws Exception {
        for (boolean xlsx : new boolean[]{true, false}) {
            Workbook workbook = newWorkbook(xlsx);
            Sheet data = workbook.createSheet("数据");
            Sheet other = workbook.createSheet("汇总");
            Row row0 = data.createRow(0);
            Row row1 = data.createRow(1);
            for (int c = 0; c < 6; c++) {
                row0.createCell(c).setCellValue(c + 1);
                row1.createCell(c).setCellValue(100 + c);
            }
            data.setColumnWidth(1, 5000);
            data.setColumnHidden(1, true);
            data.setColumnWidth(3, 7000);
            data.addMergedRegion(new CellRangeAddress(1, 2, 1, 2));
            data.addMergedRegion(new CellRangeAddress(0, 0, 3, 5));
            row0.createCell(7).setCellFormula("SUM(A1:F1)+B1+C1+D1+SUM(C1:D1)");
            other.createRow(0).createCell(0).setCellFormula("数据!B1+数据!D1+SUM(数据!A1:F1)");

            SheetStructure.change(workbook, 0, false, 1, 2, false);

            assertWorkbookRoundTrip(workbook, xlsx, reopened -> {
                Sheet d = reopened.getSheetAt(0);
                Sheet o = reopened.getSheetAt(1);
                assertEquals(1.0, d.getRow(0).getCell(0).getNumericCellValue(), 0.0);
                assertEquals(4.0, d.getRow(0).getCell(1).getNumericCellValue(), 0.0);
                assertEquals(5.0, d.getRow(0).getCell(2).getNumericCellValue(), 0.0);
                assertEquals(6.0, d.getRow(0).getCell(3).getNumericCellValue(), 0.0);
                assertNull(d.getRow(0).getCell(4));
                assertEquals(103.0, d.getRow(1).getCell(1).getNumericCellValue(), 0.0);

                String formula = d.getRow(0).getCell(5).getCellFormula();
                assertTrue(formula.contains("SUM(A1:D1)"), formula);
                assertEquals(2, countOccurrences(formula, "#REF!"), formula);
                assertTrue(formula.contains("B1"), formula);
                assertTrue(formula.contains("SUM(B1:B1)"), formula);

                String cross = o.getRow(0).getCell(0).getCellFormula();
                assertTrue(cross.contains("#REF!"), cross);
                assertTrue(cross.contains("数据!B1"), cross);
                assertTrue(cross.contains("SUM(数据!A1:D1)"), cross);

                assertEquals(7000, d.getColumnWidth(1));
                assertFalse(d.isColumnHidden(1));
                assertEquals(1, d.getNumMergedRegions());
                assertTrue(d.getMergedRegions().contains(new CellRangeAddress(0, 0, 1, 3)));
            });
        }
    }

    @Test
    void deletesLastRowAndColumnAtSheetBoundaryAndShrinksRanges() throws Exception {
        for (boolean xlsx : new boolean[]{true, false}) {
            Workbook workbook = newWorkbook(xlsx);
            int lastRowIndex = xlsx ? 1048575 : 65535;
            int lastColIndex = xlsx ? 16383 : 255;
            Sheet rows = workbook.createSheet("Rows");
            rows.createRow(0).createCell(0).setCellValue(1);
            rows.getRow(0).createCell(1).setCellFormula(
                    "SUM(A1:A" + (lastRowIndex + 1) + ")+A" + (lastRowIndex + 1));
            Row tail = rows.createRow(lastRowIndex);
            tail.createCell(0).setCellValue("末行");
            tail.createCell(1).setCellFormula("A1");

            Sheet cols = workbook.createSheet("Cols");
            cols.createRow(0).createCell(0).setCellValue(1);
            String lastCol = org.apache.poi.ss.util.CellReference.convertNumToColString(lastColIndex);
            String previousCol = org.apache.poi.ss.util.CellReference.convertNumToColString(lastColIndex - 1);
            cols.getRow(0).createCell(1).setCellFormula("SUM(A1:" + lastCol + "1)+" + lastCol + "1");
            cols.getRow(0).createCell(lastColIndex).setCellValue("末列");
            Sheet empty = workbook.createSheet("Empty");

            SheetStructure.change(workbook, 0, true, lastRowIndex, 1, false);
            SheetStructure.change(workbook, 1, false, lastColIndex, 1, false);
            SheetStructure.change(workbook, 2, true, 0, 2, true);
            SheetStructure.change(workbook, 2, true, 0, 2, false);
            SheetStructure.change(workbook, 2, false, 0, 2, true);
            SheetStructure.change(workbook, 2, false, 0, 2, false);

            assertWorkbookRoundTrip(workbook, xlsx, reopened -> {
                Sheet r = reopened.getSheetAt(0);
                assertNull(r.getRow(lastRowIndex));
                String rowFormula = r.getRow(0).getCell(1).getCellFormula();
                assertTrue(rowFormula.contains("SUM(A1:A" + lastRowIndex + ")"), rowFormula);
                assertTrue(rowFormula.contains("#REF!"), rowFormula);

                Sheet c = reopened.getSheetAt(1);
                assertNull(c.getRow(0).getCell(lastColIndex));
                String colFormula = c.getRow(0).getCell(1).getCellFormula();
                assertTrue(colFormula.contains("SUM(A1:" + previousCol + "1)"), colFormula);
                assertTrue(colFormula.contains("#REF!"), colFormula);

                Sheet e = reopened.getSheetAt(2);
                assertEquals(-1, e.getLastRowNum());
            });
        }
    }

    @Test
    void rejectsProtectedWorkbooksInvalidArgumentsAndSheetLimits() throws Exception {
        for (boolean xlsx : new boolean[]{true, false}) {
            Workbook workbook = newWorkbook(xlsx);
            Sheet sheet = workbook.createSheet("保护");
            sheet.createRow(0).createCell(0).setCellValue("x");
            sheet.protectSheet("secret");
            UnsupportedOperationException protectedError = assertThrows(UnsupportedOperationException.class,
                    () -> SheetStructure.change(workbook, 0, true, 0, 1, true));
            assertTrue(protectedError.getMessage().contains("受保护"), protectedError.getMessage());
            workbook.close();

            Workbook invalid = newWorkbook(xlsx);
            invalid.createSheet("S");
            assertThrows(IllegalArgumentException.class,
                    () -> SheetStructure.change(invalid, 0, true, -1, 1, true));
            assertThrows(IllegalArgumentException.class,
                    () -> SheetStructure.change(invalid, 0, true, 0, 0, true));
            assertThrows(IllegalArgumentException.class,
                    () -> SheetStructure.change(invalid, 2, true, 0, 1, true));

            Workbook named = newWorkbook(xlsx);
            Sheet namedSheet = named.createSheet("S");
            namedSheet.createRow(0).createCell(0).setCellValue(1);
            org.apache.poi.ss.usermodel.Name name = named.createName();
            name.setNameName("MyRange");
            name.setRefersToFormula("S!$A$1");
            UnsupportedOperationException namedError = assertThrows(UnsupportedOperationException.class,
                    () -> SheetStructure.change(named, 0, true, 0, 1, true));
            assertTrue(namedError.getMessage().contains("定义名称"), namedError.getMessage());
            named.close();

            Workbook limit = newWorkbook(xlsx);
            Sheet limitSheet = limit.createSheet("Limit");
            int lastRow = xlsx ? 1048575 : 65535;
            limitSheet.createRow(lastRow).createCell(0).setCellValue("last");
            IllegalArgumentException rowLimit = assertThrows(IllegalArgumentException.class,
                    () -> SheetStructure.change(limit, 0, true, 0, 1, true));
            assertTrue(rowLimit.getMessage().contains("最大行数"), rowLimit.getMessage());

            Sheet colLimitSheet = limit.createSheet("ColLimit");
            int lastCol = xlsx ? 16383 : 255;
            colLimitSheet.createRow(0).createCell(lastCol).setCellValue("last");
            IllegalArgumentException colLimit = assertThrows(IllegalArgumentException.class,
                    () -> SheetStructure.change(limit, 1, false, 0, 1, true));
            assertTrue(colLimit.getMessage().contains("最大列数"), colLimit.getMessage());
            limit.close();
        }
    }


    @Test
    void insertsAndDeletesAutoFilterRangesAcrossXlsxAndXlsRoundTrip() throws Exception {
        for (boolean xlsx : new boolean[]{true, false}) {
            Workbook insertRows = filteredWorkbook(xlsx, new CellRangeAddress(0, 3, 1, 3));
            SheetStructure.change(insertRows, 0, true, 2, 2, true);
            assertWorkbookRoundTrip(insertRows, xlsx, reopened -> {
                assertFilterRange(reopened, xlsx, "B1:D6");
                if (!xlsx) {
                    assertHssfButtons((HSSFSheet) reopened.getSheetAt(0), 0, 0, 1, 3);
                }
            });

            Workbook deleteRows = filteredWorkbook(xlsx, new CellRangeAddress(0, 3, 1, 3));
            SheetStructure.change(deleteRows, 0, true, 1, 2, false);
            assertWorkbookRoundTrip(deleteRows, xlsx, reopened -> {
                assertFilterRange(reopened, xlsx, "B1:D2");
                if (!xlsx) {
                    assertHssfButtons((HSSFSheet) reopened.getSheetAt(0), 0, 0, 1, 3);
                }
            });

            Workbook insertColumns = filteredWorkbook(xlsx, new CellRangeAddress(0, 3, 1, 3));
            SheetStructure.change(insertColumns, 0, false, 3, 2, true);
            assertWorkbookRoundTrip(insertColumns, xlsx, reopened -> {
                assertFilterRange(reopened, xlsx, "B1:F4");
                if (!xlsx) {
                    assertHssfButtons((HSSFSheet) reopened.getSheetAt(0), 0, 0, 1, 5);
                }
            });

            Workbook deleteColumns = filteredWorkbook(xlsx, new CellRangeAddress(0, 3, 1, 3));
            SheetStructure.change(deleteColumns, 0, false, 2, 1, false);
            assertWorkbookRoundTrip(deleteColumns, xlsx, reopened -> {
                assertFilterRange(reopened, xlsx, "B1:C4");
                if (!xlsx) {
                    assertHssfButtons((HSSFSheet) reopened.getSheetAt(0), 0, 0, 1, 2);
                }
            });
        }
    }

    @Test
    void removesAutoFilterMetadataWhenFilterRangeIsFullyDeleted() throws Exception {
        for (boolean xlsx : new boolean[]{true, false}) {
            Workbook deletedColumns = filteredWorkbook(xlsx, new CellRangeAddress(0, 3, 1, 3));
            if (xlsx) {
                addXssfFilterColumn((XSSFSheet) deletedColumns.getSheetAt(0), 0);
                addXssfFilterColumn((XSSFSheet) deletedColumns.getSheetAt(0), 2);
            }
            SheetStructure.change(deletedColumns, 0, false, 1, 3, false);
            assertWorkbookRoundTrip(deletedColumns, xlsx, reopened -> assertNoAutoFilter(reopened));

            Workbook deletedRows = filteredWorkbook(xlsx, new CellRangeAddress(0, 3, 1, 3));
            if (xlsx) {
                addXssfFilterColumn((XSSFSheet) deletedRows.getSheetAt(0), 0);
            }
            SheetStructure.change(deletedRows, 0, true, 0, 4, false);
            assertWorkbookRoundTrip(deletedRows, xlsx, reopened -> assertNoAutoFilter(reopened));
        }
    }

    @Test
    void transformsXssfFilterColumnColIdsAcrossColumnInsertAndDelete() throws Exception {
        Workbook inserted = xssfFilteredWorkbook(new CellRangeAddress(0, 2, 1, 4), 0, 2, 3);
        SheetStructure.change(inserted, 0, false, 3, 2, true);
        assertWorkbookRoundTrip(inserted, true, reopened -> {
            XSSFSheet sheet = (XSSFSheet) reopened.getSheetAt(0);
            assertEquals("B1:G3", sheet.getCTWorksheet().getAutoFilter().getRef());
            assertEquals(List.of(0, 4, 5), xssfFilterColumnIds(sheet));
            assertTrue(filterDatabaseName(reopened, 0).getRefersToFormula().contains("$B$1:$G$3"));
        });

        Workbook insertedBeforeRange = xssfFilteredWorkbook(new CellRangeAddress(0, 2, 1, 4), 0, 2, 3);
        SheetStructure.change(insertedBeforeRange, 0, false, 0, 2, true);
        assertWorkbookRoundTrip(insertedBeforeRange, true, reopened -> {
            XSSFSheet sheet = (XSSFSheet) reopened.getSheetAt(0);
            assertEquals("D1:G3", sheet.getCTWorksheet().getAutoFilter().getRef());
            assertEquals(List.of(0, 2, 3), xssfFilterColumnIds(sheet));
        });

        Workbook deletedBeforeTarget = xssfFilteredWorkbook(new CellRangeAddress(0, 2, 1, 4), 0, 2, 3);
        SheetStructure.change(deletedBeforeTarget, 0, false, 2, 1, false);
        assertWorkbookRoundTrip(deletedBeforeTarget, true, reopened -> {
            XSSFSheet sheet = (XSSFSheet) reopened.getSheetAt(0);
            assertEquals("B1:D3", sheet.getCTWorksheet().getAutoFilter().getRef());
            assertEquals(List.of(0, 1, 2), xssfFilterColumnIds(sheet));
        });

        Workbook deletedCoveringTargets = xssfFilteredWorkbook(new CellRangeAddress(0, 2, 1, 4), 0, 2, 3);
        SheetStructure.change(deletedCoveringTargets, 0, false, 3, 2, false);
        assertWorkbookRoundTrip(deletedCoveringTargets, true, reopened -> {
            XSSFSheet sheet = (XSSFSheet) reopened.getSheetAt(0);
            assertEquals("B1:C3", sheet.getCTWorksheet().getAutoFilter().getRef());
            assertEquals(List.of(0), xssfFilterColumnIds(sheet));
            assertTrue(filterDatabaseName(reopened, 0).getRefersToFormula().contains("$B$1:$C$3"));
        });
    }

    @Test
    void rejectsUnsafeAutoFilterMetadataAndStillRejectsNormalNames() throws Exception {
        XSSFWorkbook namedAndFiltered = new XSSFWorkbook();
        XSSFSheet namedSheet = namedAndFiltered.createSheet("S");
        namedSheet.createRow(0).createCell(0).setCellValue(1);
        namedSheet.setAutoFilter(new CellRangeAddress(0, 0, 0, 0));
        Name extra = namedAndFiltered.createName();
        extra.setNameName("MyRange");
        extra.setRefersToFormula("S!$A$1");
        UnsupportedOperationException nameError = assertThrows(UnsupportedOperationException.class,
                () -> SheetStructure.change(namedAndFiltered, 0, true, 0, 1, true));
        assertTrue(nameError.getMessage().contains("定义名称"), nameError.getMessage());
        namedAndFiltered.close();

        XSSFWorkbook sorted = new XSSFWorkbook();
        XSSFSheet sortedSheet = sorted.createSheet("S");
        sortedSheet.createRow(0).createCell(0).setCellValue(1);
        sortedSheet.setAutoFilter(new CellRangeAddress(0, 0, 0, 0));
        sortedSheet.getCTWorksheet().getAutoFilter().addNewSortState();
        UnsupportedOperationException sortError = assertThrows(UnsupportedOperationException.class,
                () -> SheetStructure.change(sorted, 0, true, 0, 1, true));
        assertTrue(sortError.getMessage().contains("自动筛选"), sortError.getMessage());
        sorted.close();

        HSSFWorkbook decorated = new HSSFWorkbook();
        HSSFSheet decoratedSheet = decorated.createSheet("S");
        decoratedSheet.createRow(0).createCell(0).setCellValue(1);
        decoratedSheet.setAutoFilter(new CellRangeAddress(0, 0, 0, 0));
        decoratedSheet.getDrawingPatriarch().createSimpleShape(
                new HSSFClientAnchor(0, 0, 0, 0, (short) 0, 1, (short) 1, 2));
        UnsupportedOperationException drawingError = assertThrows(UnsupportedOperationException.class,
                () -> SheetStructure.change(decorated, 0, true, 0, 1, true));
        assertTrue(drawingError.getMessage().contains("图形"), drawingError.getMessage());
        decorated.close();
    }

    private static final String MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    private static Workbook filteredWorkbook(boolean xlsx, CellRangeAddress filterRange) {
        Workbook workbook = newWorkbook(xlsx);
        Sheet sheet = workbook.createSheet("数据");
        for (int r = 0; r <= filterRange.getLastRow() + 1; r++) {
            Row row = sheet.createRow(r);
            for (int c = 0; c <= filterRange.getLastColumn() + 1; c++) {
                row.createCell(c).setCellValue(r * 10 + c);
            }
        }
        sheet.setAutoFilter(filterRange);
        return workbook;
    }

    private static Workbook xssfFilteredWorkbook(CellRangeAddress filterRange, int... colIds) {
        Workbook workbook = newWorkbook(true);
        Sheet sheet = workbook.createSheet("数据");
        for (int r = 0; r <= filterRange.getLastRow() + 1; r++) {
            Row row = sheet.createRow(r);
            for (int c = 0; c <= filterRange.getLastColumn() + 1; c++) {
                row.createCell(c).setCellValue(r * 10 + c);
            }
        }
        sheet.setAutoFilter(filterRange);
        for (int colId : colIds) {
            addXssfFilterColumn((XSSFSheet) sheet, colId);
        }
        return workbook;
    }

    private static void addXssfFilterColumn(XSSFSheet sheet, int colId) {
        CTAutoFilter autoFilter = sheet.getCTWorksheet().getAutoFilter();
        try (XmlCursor cursor = autoFilter.newCursor()) {
            cursor.toEndToken();
            cursor.beginElement(new javax.xml.namespace.QName(MAIN_NS, "filterColumn"));
            cursor.insertAttributeWithValue(new javax.xml.namespace.QName("colId"), Integer.toString(colId));
        }
    }

    private static List<Integer> xssfFilterColumnIds(XSSFSheet sheet) {
        List<Integer> result = new ArrayList<>();
        CTAutoFilter autoFilter = sheet.getCTWorksheet().getAutoFilter();
        try (XmlCursor cursor = autoFilter.newCursor()) {
            boolean hasChild = cursor.toFirstChild();
            while (hasChild) {
                if ("filterColumn".equals(cursor.getName().getLocalPart())) {
                    result.add(Integer.parseInt(
                            cursor.getAttributeText(new javax.xml.namespace.QName("colId"))));
                }
                hasChild = cursor.toNextSibling();
            }
        }
        return result;
    }

    private static Name filterDatabaseName(Workbook workbook, int sheetIndex) {
        for (Name name : workbook.getAllNames()) {
            String nameText = name.getNameName();
            if (nameText != null && ("_xlnm._FilterDatabase".equalsIgnoreCase(nameText)
                    || "_FilterDatabase".equalsIgnoreCase(nameText))
                    && name.getSheetIndex() == sheetIndex) {
                return name;
            }
        }
        return null;
    }

    private static void assertFilterRange(Workbook workbook, boolean ignoredXlsx, String expected) {
        Sheet sheet = workbook.getSheetAt(0);
        if (sheet instanceof XSSFSheet) {
            assertEquals(expected, ((XSSFSheet) sheet).getCTWorksheet().getAutoFilter().getRef());
        } else {
            Name name = filterDatabaseName(workbook, 0);
            assertNotNull(name, "缺少筛选范围名称");
            String ref = name.getRefersToFormula();
            String range = ref.substring(ref.lastIndexOf('!') + 1).replace("$", "");
            assertEquals(expected, range, ref);
        }
    }

    private static void assertNoAutoFilter(Workbook workbook) {
        Sheet sheet = workbook.getSheetAt(0);
        assertNull(filterDatabaseName(workbook, 0));
        if (sheet instanceof XSSFSheet xs) {
            assertFalse(xs.getCTWorksheet().isSetAutoFilter());
        } else {
            HSSFSheet hs = (HSSFSheet) sheet;
            assertNull(hs.getSheet().findFirstRecordBySid(AutoFilterInfoRecord.sid));
            assertTrue(hssfButtonAnchors(hs).isEmpty());
        }
    }

    private static void assertHssfButtons(HSSFSheet sheet, int firstRow, int lastRow, int firstCol, int lastCol) {
        List<int[]> anchors = hssfButtonAnchors(sheet);
        assertEquals(lastCol - firstCol + 1, anchors.size(), "筛选按钮数量不正确");
        for (int col = firstCol; col <= lastCol; col++) {
            int expectedCol = col;
            boolean matched = anchors.stream().anyMatch(a -> a[0] == firstRow && a[2] == lastRow + 1
                    && a[1] == expectedCol && a[3] == expectedCol + 1);
            assertTrue(matched, "缺少列 " + col + " 的筛选按钮: "
                    + anchors.stream().map(Arrays::toString).toList());
        }
    }

    private static List<int[]> hssfButtonAnchors(HSSFSheet sheet) {
        List<int[]> result = new ArrayList<>();
        HSSFPatriarch patriarch = sheet.getDrawingPatriarch();
        if (patriarch == null) {
            return result;
        }
        for (HSSFShape shape : patriarch.getChildren()) {
            HSSFClientAnchor anchor = (HSSFClientAnchor) shape.getAnchor();
            result.add(new int[]{anchor.getRow1(), anchor.getCol1(), anchor.getRow2(), anchor.getCol2()});
        }
        return result;
    }

    private static Workbook newWorkbook(boolean xlsx) {
        return xlsx ? new XSSFWorkbook() : new HSSFWorkbook();
    }

    private static void assertWorkbookRoundTrip(Workbook workbook, boolean xlsx,
                                                Consumer<Workbook> assertions) throws Exception {
        String suffix = xlsx ? ".xlsx" : ".xls";
        Path file = Files.createTempFile("sheet-structure-", suffix);
        try {
            try (OutputStream out = Files.newOutputStream(file)) {
                workbook.write(out);
            }
            workbook.close();
            try (InputStream in = Files.newInputStream(file);
                 Workbook reopened = WorkbookFactory.create(in)) {
                assertions.accept(reopened);
            }
        } finally {
            Files.deleteIfExists(file);
        }
    }

    private static int countOccurrences(String text, String needle) {
        int count = 0;
        int offset = 0;
        while ((offset = text.indexOf(needle, offset)) >= 0) {
            count++;
            offset += needle.length();
        }
        return count;
    }
}
