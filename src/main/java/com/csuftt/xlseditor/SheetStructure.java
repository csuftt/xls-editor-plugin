package com.csuftt.xlseditor;

import org.apache.poi.hssf.model.InternalSheet;
import org.apache.poi.hssf.model.InternalWorkbook;
import org.apache.poi.hssf.record.AutoFilterInfoRecord;
import org.apache.poi.hssf.record.ColumnInfoRecord;
import org.apache.poi.hssf.record.NameRecord;
import org.apache.poi.hssf.record.RecordBase;
import org.apache.poi.hssf.record.RowRecord;
import org.apache.poi.hssf.record.TableRecord;
import org.apache.poi.hssf.record.aggregates.ColumnInfoRecordsAggregate;
import org.apache.poi.hssf.usermodel.HSSFAnchor;
import org.apache.poi.hssf.usermodel.HSSFClientAnchor;
import org.apache.poi.hssf.usermodel.HSSFEvaluationWorkbook;
import org.apache.poi.hssf.usermodel.HSSFPatriarch;
import org.apache.poi.hssf.usermodel.HSSFShape;
import org.apache.poi.hssf.usermodel.HSSFSimpleShape;
import org.apache.poi.hssf.usermodel.HSSFRow;
import org.apache.poi.hssf.usermodel.HSSFSheet;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.formula.FormulaParser;
import org.apache.poi.ss.formula.FormulaRenderer;
import org.apache.poi.ss.formula.FormulaRenderingWorkbook;
import org.apache.poi.ss.formula.FormulaShifter;
import org.apache.poi.ss.formula.FormulaType;
import org.apache.poi.ss.formula.ptg.Area3DPtg;
import org.apache.poi.ss.formula.ptg.Area3DPxg;
import org.apache.poi.ss.formula.ptg.AreaPtgBase;
import org.apache.poi.ss.formula.ptg.NamePtg;
import org.apache.poi.ss.formula.ptg.NameXPtg;
import org.apache.poi.ss.formula.ptg.NameXPxg;
import org.apache.poi.ss.formula.ptg.Ptg;
import org.apache.poi.ss.formula.ptg.Ref3DPtg;
import org.apache.poi.ss.formula.ptg.Ref3DPxg;
import org.apache.poi.ss.formula.ptg.RefPtgBase;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Name;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFEvaluationWorkbook;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.xmlbeans.XmlCursor;
import org.apache.xmlbeans.XmlObject;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTAutoFilter;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTCol;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTCols;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTCellFormula;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTRow;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTWorkbookProtection;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.STCellFormulaType;

import javax.xml.namespace.QName;
import java.lang.reflect.Field;
import java.lang.reflect.Method;
import java.util.ArrayList;
import java.util.HashSet;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.TreeMap;

/**
 * 在 POI 工作簿中插入或删除整行/整列，并同步调整公式、合并区域、行高列宽、隐藏与默认样式。
 *
 * <p>调用方负责在调用前克隆工作簿；本类不保存、不负责历史与事务。索引均为 0 基：
 * {@code insert=true} 时在 {@code index} 之前插入 {@code count} 行/列，
 * {@code insert=false} 时从 {@code index} 开始删除 {@code count} 行/列。</p>
 *
 * <p>为保证移动可靠，包含受保护工作表、定义名称、数组公式/数据表、外部链接、图形/图表/批注、
 * 表格/透视表、数据验证、条件格式、超链接或自动筛选的工作簿会被明确拒绝，并抛出带中文说明的异常。</p>
 */
final class SheetStructure {
    private static final short HSSF_DEFAULT_XF = new RowRecord(0).getXFIndex();

    private SheetStructure() {
    }

    static void change(Workbook workbook, int sheetIndex, boolean rows, int index, int count, boolean insert) {
        if (workbook == null) {
            throw new IllegalArgumentException("工作簿不能为空");
        }
        if (!(workbook instanceof XSSFWorkbook) && !(workbook instanceof HSSFWorkbook)) {
            throw new UnsupportedOperationException("仅支持 .xls 与 .xlsx 工作簿");
        }
        if (sheetIndex < 0 || sheetIndex >= workbook.getNumberOfSheets()) {
            throw new IllegalArgumentException("工作表索引超出范围: " + sheetIndex);
        }
        if (index < 0) {
            throw new IllegalArgumentException("起始行/列索引不能为负数: " + index);
        }
        if (count <= 0) {
            throw new IllegalArgumentException("插入或删除的行/列数量必须大于 0: " + count);
        }
        SpreadsheetVersion version = workbook.getSpreadsheetVersion();
        int maxRow = version.getLastRowIndex();
        int maxCol = version.getLastColumnIndex();
        int maxIndex = rows ? maxRow : maxCol;
        if (index > maxIndex) {
            throw new IllegalArgumentException((rows ? "起始行" : "起始列") + "索引超出工作表上限 "
                    + maxIndex + ": " + index);
        }
        long endExclusive = (long) index + count;
        if (endExclusive > (long) maxIndex + 1) {
            throw new IllegalArgumentException((rows ? "行" : "列") + "范围超出工作表最大"
                    + (rows ? "行数" : "列数") + " " + (maxIndex + 1) + ": index=" + index + ", count=" + count);
        }

        Sheet sheet = workbook.getSheetAt(sheetIndex);
        rejectUnsupported(workbook, sheet);

        // 记录被修改工作表的结构信息和整个工作簿的公式，所有校验和公式预计算在真正修改前完成。
        List<CellRangeAddress> merges = new ArrayList<>();
        for (int i = 0; i < sheet.getNumMergedRegions(); i++) {
            merges.add(sheet.getMergedRegion(i));
        }
        List<RowMeta> rowMetas = captureRowMetas(sheet);
        ColumnPlan columnPlan = captureColumnPlan(sheet, rows, index, count, insert, maxCol);
        int lastRow = lastPhysicalRow(sheet);
        int lastCellCol = lastCellColumn(sheet);

        int lastOccupiedRow = Math.max(lastRow, maxMergeRow(merges));
        int lastOccupiedCol = Math.max(lastCellCol, Math.max(maxMergeCol(merges), columnPlan.maxOriginalColumn()));
        if (insert) {
            if (rows) {
                if (lastOccupiedRow >= index && (long) lastOccupiedRow + count > maxRow) {
                    throw new IllegalArgumentException("插入后将超出工作表最大行数 " + (maxRow + 1)
                            + "（当前最后一行索引 " + lastOccupiedRow + "，插入 " + count + " 行）");
                }
            } else if (lastOccupiedCol >= index && (long) lastOccupiedCol + count > maxCol) {
                throw new IllegalArgumentException("插入后将超出工作表最大列数 " + (maxCol + 1)
                        + "（当前最后一列索引 " + lastOccupiedCol + "，插入 " + count + " 列）");
            }
        }

        List<CellRangeAddress> newMerges = transformMerges(merges, rows, index, count, insert, maxRow, maxCol);
        AutoFilterPlan autoFilterPlan = captureAutoFilterPlan(
                workbook, sheet, sheetIndex, rows, index, count, insert, maxRow, maxCol);
        List<FormulaSnapshot> formulaSnapshots = captureFormulas(workbook);
        List<FormulaUpdate> formulaUpdates = adjustFormulas(
                workbook, formulaSnapshots, sheetIndex, rows, index, count, insert, maxRow, maxCol);

        // 以下开始实际修改工作簿；若此处抛异常，调用方应丢弃克隆的工作簿。
        removeAllMergedRegions(sheet);
        if (rows) {
            shiftRows(sheet, index, count, insert, lastRow);
        } else {
            shiftColumns(sheet, index, count, insert, lastCellCol);
        }
        restoreRowMetas(sheet, rowMetas, rows, index, count, insert, lastRow, maxRow);
        columnPlan.apply(sheet);
        for (CellRangeAddress merged : newMerges) {
            sheet.addMergedRegion(merged);
        }
        if (autoFilterPlan != null) {
            autoFilterPlan.apply();
        }
        applyFormulas(workbook, formulaUpdates);
    }

    // ---------------------------------------------------------------------
    // 校验与不支持特性
    // ---------------------------------------------------------------------

    private static void rejectUnsupported(Workbook workbook, Sheet targetSheet) {
        if (targetSheet.getProtect()) {
            throw new UnsupportedOperationException("工作表“" + targetSheet.getSheetName()
                    + "”受保护，不能安全插入或删除行列");
        }
        if (workbook instanceof XSSFWorkbook xwb) {
            if (!xwb.getExternalLinksTable().isEmpty()) {
                throw new UnsupportedOperationException("工作簿包含外部链接，暂不支持安全移动行列");
            }
            if (!xwb.getPivotTables().isEmpty()) {
                throw new UnsupportedOperationException("工作簿包含数据透视表，暂不支持安全移动行列");
            }
            if (xwb.getCTWorkbook().isSetWorkbookProtection()) {
                CTWorkbookProtection protection = xwb.getCTWorkbook().getWorkbookProtection();
                if (protection.getLockStructure()) {
                    throw new UnsupportedOperationException("工作簿结构受保护，不能插入或删除行列");
                }
            }
        } else if (workbook instanceof HSSFWorkbook hwb) {
            if (hwb.isWriteProtected()) {
                throw new UnsupportedOperationException("工作簿受写保护，不能安全插入或删除行列");
            }
        }
        for (Sheet sheet : workbook) {
            String name = sheet.getSheetName();
            if (!sheet.getCellComments().isEmpty()) {
                throw new UnsupportedOperationException("工作表“" + name + "”包含批注，暂不支持安全移动行列");
            }
            if (!sheet.getDataValidations().isEmpty()) {
                throw new UnsupportedOperationException("工作表“" + name + "”包含数据验证，暂不支持安全移动行列");
            }
            if (sheet.getSheetConditionalFormatting().getNumConditionalFormattings() > 0) {
                throw new UnsupportedOperationException("工作表“" + name + "”包含条件格式，暂不支持安全移动行列");
            }
            if (!sheet.getHyperlinkList().isEmpty()) {
                throw new UnsupportedOperationException("工作表“" + name + "”包含超链接，暂不支持安全移动行列");
            }
            if (sheet instanceof XSSFSheet xs) {
                if (!xs.getTables().isEmpty()) {
                    throw new UnsupportedOperationException("工作表“" + name + "”包含表格对象，暂不支持安全移动行列");
                }
                if (!xs.getPivotTables().isEmpty()) {
                    throw new UnsupportedOperationException("工作表“" + name + "”包含数据透视表，暂不支持安全移动行列");
                }
            } else if (sheet instanceof HSSFSheet hs) {
                InternalSheet internal = hs.getSheet();
                if (internal.findFirstRecordBySid(TableRecord.sid) != null) {
                    throw new UnsupportedOperationException("工作表“" + name + "”包含数据表公式，暂不支持安全移动行列");
                }
            }
            boolean hasDrawing = false;
            if (sheet instanceof XSSFSheet xs) {
                hasDrawing = xs.getCTWorksheet().isSetDrawing()
                        || xs.getCTWorksheet().isSetLegacyDrawing()
                        || xs.getCTWorksheet().isSetLegacyDrawingHF();
            } else if (sheet instanceof HSSFSheet hs) {
                HSSFPatriarch patriarch = hs.getDrawingPatriarch();
                hasDrawing = patriarch != null && !patriarch.getChildren().isEmpty();
                if (hasDrawing && onlyHssfFilterControls(hs)) {
                    hasDrawing = false;
                }
            }
            if (hasDrawing) {
                throw new UnsupportedOperationException("工作表“" + name + "”包含图形、图表或图片，暂不支持安全移动行列");
            }
        }
        validateDefinedNames(workbook);
    }

    private static void validateDefinedNames(Workbook workbook) {
        if (workbook instanceof XSSFWorkbook xwb) {
            for (Name name : xwb.getAllNames()) {
                if (!isFilterDatabaseName(name)) {
                    throw new UnsupportedOperationException("工作簿包含定义名称，暂不支持安全移动行列");
                }
            }
        } else if (workbook instanceof HSSFWorkbook hwb) {
            InternalWorkbook internalWorkbook = hwb.getInternalWorkbook();
            for (int i = 0; i < internalWorkbook.getNumNames(); i++) {
                NameRecord record = internalWorkbook.getNameRecord(i);
                if (record == null || !record.isBuiltInName()
                        || record.getBuiltInName() != NameRecord.BUILTIN_FILTER_DB) {
                    throw new UnsupportedOperationException("工作簿包含定义名称，暂不支持安全移动行列");
                }
            }
        }
    }

    private static boolean isFilterDatabaseName(Name name) {
        return name != null && name.getSheetIndex() >= 0
                && "_xlnm._FilterDatabase".equalsIgnoreCase(name.getNameName());
    }

    private static boolean onlyHssfFilterControls(HSSFSheet sheet) {
        if (sheet.getSheet().findFirstRecordBySid(AutoFilterInfoRecord.sid) == null) {
            return false;
        }
        HSSFPatriarch patriarch = sheet.getDrawingPatriarch();
        if (patriarch == null) {
            return false;
        }
        for (HSSFShape shape : patriarch.getChildren()) {
            if (!(shape instanceof HSSFSimpleShape simple)
                    || simple.getShapeType() != HSSFSimpleShape.OBJECT_TYPE_COMBO_BOX) {
                return false;
            }
        }
        return true;
    }

    private static boolean isHssfFilterDatabaseName(Name name) {
        if (name == null || name.getSheetIndex() < 0) {
            return false;
        }
        String nameText = name.getNameName();
        return nameText != null && ("_xlnm._FilterDatabase".equalsIgnoreCase(nameText)
                || "_FilterDatabase".equalsIgnoreCase(nameText));
    }

    private static Name findFilterDatabaseName(Workbook workbook, int sheetIndex) {
        for (Name name : workbook.getAllNames()) {
            if (isFilterDatabaseName(name) && name.getSheetIndex() == sheetIndex) {
                return name;
            }
        }
        return null;
    }


    // ---------------------------------------------------------------------
    // 自动筛选：范围、筛选条件与 XLS 筛选按钮
    // ---------------------------------------------------------------------

    private record AutoFilterRange(int firstRow, int lastRow, int firstCol, int lastCol) {
        int colCount() {
            return lastCol - firstCol + 1;
        }

        String format() {
            return new CellRangeAddress(firstRow, lastRow, firstCol, lastCol).formatAsString();
        }

        String absoluteFormula(String sheetName) {
            CellReference start = new CellReference(sheetName, firstRow, firstCol, true, true);
            CellReference end = new CellReference(null, lastRow, lastCol, true, true);
            return start.formatAsString() + ":" + end.formatAsString();
        }
    }

    private interface AutoFilterPlan {
        void apply();
    }

    private record HssfFilterButton(HSSFShape shape, HSSFClientAnchor anchor, int column) {
    }

    private record HssfButtonMove(HSSFShape shape, HSSFClientAnchor anchor, Integer newColumn) {
    }

    private static final QName FILTER_COLUMN_ATTR = new QName("colId");

    private static AutoFilterPlan captureAutoFilterPlan(Workbook workbook, Sheet sheet, int sheetIndex,
                                                        boolean rows, int index, int count, boolean insert,
                                                        int maxRow, int maxCol) {
        if (workbook instanceof XSSFWorkbook xwb && sheet instanceof XSSFSheet xs) {
            return captureXssfAutoFilter(xwb, xs, sheetIndex, rows, index, count, insert, maxRow, maxCol);
        }
        if (workbook instanceof HSSFWorkbook hwb && sheet instanceof HSSFSheet hs) {
            return captureHssfAutoFilter(hwb, hs, sheetIndex, rows, index, count, insert, maxRow, maxCol);
        }
        return null;
    }

    private static AutoFilterRange transformAutoFilterRange(AutoFilterRange range, boolean rows, int index,
                                                            int count, boolean insert, int maxRow, int maxCol) {
        int firstRow = range.firstRow();
        int lastRow = range.lastRow();
        int firstCol = range.firstCol();
        int lastCol = range.lastCol();
        if (rows) {
            int[] axis = transformInterval(firstRow, lastRow, index, count, insert);
            if (axis == null) {
                return null;
            }
            firstRow = axis[0];
            lastRow = axis[1];
        } else {
            int[] axis = transformInterval(firstCol, lastCol, index, count, insert);
            if (axis == null) {
                return null;
            }
            firstCol = axis[0];
            lastCol = axis[1];
        }
        if (firstRow < 0 || lastRow < firstRow || firstCol < 0 || lastCol < firstCol
                || lastRow > maxRow || lastCol > maxCol) {
            throw new IllegalArgumentException("调整后的自动筛选范围超出工作表行列上限");
        }
        return new AutoFilterRange(firstRow, lastRow, firstCol, lastCol);
    }

    private static Integer transformCoordinate(int coordinate, int index, int count, boolean insert) {
        if (insert) {
            return coordinate >= index ? coordinate + count : coordinate;
        }
        if (coordinate >= index && coordinate < index + count) {
            return null;
        }
        return coordinate >= index + count ? coordinate - count : coordinate;
    }

    private static AutoFilterPlan captureXssfAutoFilter(XSSFWorkbook workbook, XSSFSheet sheet, int sheetIndex,
                                                        boolean rows, int index, int count, boolean insert,
                                                        int maxRow, int maxCol) {
        if (sheet.getCTWorksheet().isSetSortState()) {
            throw new UnsupportedOperationException("工作表“" + sheet.getSheetName()
                    + "”包含排序状态，暂不支持安全移动行列");
        }
        boolean hasAutoFilter = sheet.getCTWorksheet().isSetAutoFilter();
        Name filterName = findFilterDatabaseName(workbook, sheetIndex);
        if (!hasAutoFilter) {
            if (filterName != null) {
                throw new UnsupportedOperationException("工作表“" + sheet.getSheetName()
                        + "”包含自动筛选名称但缺少自动筛选范围，暂不支持安全移动行列");
            }
            return null;
        }
        CTAutoFilter autoFilter = sheet.getCTWorksheet().getAutoFilter();
        if (autoFilter.isSetSortState() || autoFilter.isSetExtLst()) {
            throw new UnsupportedOperationException("工作表“" + sheet.getSheetName()
                    + "”的自动筛选包含排序状态或扩展信息，暂不支持安全移动行列");
        }
        String ref = autoFilter.getRef();
        if (ref == null || ref.trim().isEmpty()) {
            throw new UnsupportedOperationException("工作表“" + sheet.getSheetName()
                    + "”的自动筛选缺少有效范围，暂不支持安全移动行列");
        }
        AutoFilterRange range;
        try {
            CellRangeAddress address = CellRangeAddress.valueOf(ref.trim());
            range = new AutoFilterRange(address.getFirstRow(), address.getLastRow(),
                    address.getFirstColumn(), address.getLastColumn());
        } catch (RuntimeException ex) {
            throw new UnsupportedOperationException("工作表“" + sheet.getSheetName()
                    + "”的自动筛选范围无法解析: " + ref, ex);
        }
        if (range.firstRow() < 0 || range.lastRow() > maxRow
                || range.firstCol() < 0 || range.lastCol() > maxCol) {
            throw new UnsupportedOperationException("工作表“" + sheet.getSheetName()
                    + "”的自动筛选范围无效: " + ref);
        }

        List<Integer> originalColIds = new ArrayList<>();
        Set<Integer> seenColIds = new HashSet<>();
        try (XmlCursor cursor = autoFilter.newCursor()) {
            boolean hasChild = cursor.toFirstChild();
            while (hasChild) {
                String childName = cursor.getName().getLocalPart();
                if (!"filterColumn".equals(childName)) {
                    throw new UnsupportedOperationException("工作表“" + sheet.getSheetName()
                            + "”的自动筛选包含暂不支持的元数据: " + childName);
                }
                XmlObject column = cursor.getObject();
                try (XmlCursor columnCursor = column.newCursor()) {
                    if (columnCursor.toFirstChild()) {
                        do {
                            if ("extLst".equals(columnCursor.getName().getLocalPart())) {
                                throw new UnsupportedOperationException("工作表“" + sheet.getSheetName()
                                        + "”的自动筛选条件包含扩展信息，暂不支持安全移动行列");
                            }
                        } while (columnCursor.toNextSibling());
                    }
                }
                String colIdText = cursor.getAttributeText(FILTER_COLUMN_ATTR);
                if (colIdText == null || colIdText.trim().isEmpty()) {
                    throw new UnsupportedOperationException("工作表“" + sheet.getSheetName()
                            + "”的自动筛选条件缺少列编号，暂不支持安全移动行列");
                }
                int colId;
                try {
                    colId = Integer.parseInt(colIdText.trim());
                } catch (NumberFormatException ex) {
                    throw new UnsupportedOperationException("工作表“" + sheet.getSheetName()
                            + "”的自动筛选条件列编号无效: " + colIdText, ex);
                }
                if (colId < 0 || colId >= range.colCount()) {
                    throw new UnsupportedOperationException("工作表“" + sheet.getSheetName()
                            + "”的自动筛选条件列编号超出筛选范围: " + colId);
                }
                if (!seenColIds.add(colId)) {
                    throw new UnsupportedOperationException("工作表“" + sheet.getSheetName()
                            + "”的自动筛选包含重复的筛选条件列编号: " + colId);
                }
                originalColIds.add(colId);
                hasChild = cursor.toNextSibling();
            }
        }

        AutoFilterRange newRange = transformAutoFilterRange(range, rows, index, count, insert, maxRow, maxCol);
        List<Integer> newColIds = new ArrayList<>();
        if (newRange != null) {
            for (int colId : originalColIds) {
                if (rows) {
                    newColIds.add(colId);
                    continue;
                }
                Integer moved = transformCoordinate(range.firstCol() + colId, index, count, insert);
                if (moved == null) {
                    newColIds.add(null);
                    continue;
                }
                int relative = moved - newRange.firstCol();
                if (relative < 0 || relative >= newRange.colCount()) {
                    throw new IllegalStateException("自动筛选条件列变换结果无效");
                }
                newColIds.add(relative);
            }
        }
        final Name targetName = filterName;
        final String formula = newRange == null ? null : newRange.absoluteFormula(sheet.getSheetName());
        return () -> {
            if (newRange == null) {
                sheet.getCTWorksheet().unsetAutoFilter();
                if (targetName != null) {
                    workbook.removeName(targetName);
                }
                return;
            }
            CTAutoFilter live = sheet.getCTWorksheet().getAutoFilter();
            List<XmlObject> columns = new ArrayList<>();
            try (XmlCursor cursor = live.newCursor()) {
                boolean hasChild = cursor.toFirstChild();
                while (hasChild) {
                    if ("filterColumn".equals(cursor.getName().getLocalPart())) {
                        columns.add(cursor.getObject());
                    }
                    hasChild = cursor.toNextSibling();
                }
            }
            if (columns.size() != newColIds.size()) {
                throw new IllegalStateException("自动筛选条件列数量与预期不一致");
            }
            for (int i = columns.size() - 1; i >= 0; i--) {
                Integer newColId = newColIds.get(i);
                try (XmlCursor cursor = columns.get(i).newCursor()) {
                    if (newColId == null) {
                        cursor.removeXml();
                    } else {
                        cursor.setAttributeText(FILTER_COLUMN_ATTR, Integer.toString(newColId));
                    }
                }
            }
            live.setRef(newRange.format());
            if (targetName != null) {
                targetName.setRefersToFormula(formula);
            }
        };
    }

    private static AutoFilterPlan captureHssfAutoFilter(HSSFWorkbook workbook, HSSFSheet sheet, int sheetIndex,
                                                        boolean rows, int index, int count, boolean insert,
                                                        int maxRow, int maxCol) {
        InternalSheet internal = sheet.getSheet();
        AutoFilterInfoRecord filterInfo =
                (AutoFilterInfoRecord) internal.findFirstRecordBySid(AutoFilterInfoRecord.sid);
        InternalWorkbook internalWorkbook = workbook.getInternalWorkbook();
        NameRecord filterNameRecord =
                internalWorkbook.getSpecificBuiltinRecord(NameRecord.BUILTIN_FILTER_DB, sheetIndex + 1);
        HSSFPatriarch patriarch = sheet.getDrawingPatriarch();
        List<HSSFShape> shapes = patriarch == null ? List.of() : new ArrayList<>(patriarch.getChildren());
        if (filterInfo == null) {
            if (filterNameRecord != null) {
                throw new UnsupportedOperationException("工作表“" + sheet.getSheetName()
                        + "”包含自动筛选名称但缺少自动筛选信息，暂不支持安全移动行列");
            }
            return null;
        }
        if (filterNameRecord == null) {
            throw new UnsupportedOperationException("工作表“" + sheet.getSheetName()
                    + "”的 XLS 自动筛选缺少筛选范围名称，暂不支持安全移动行列");
        }
        AutoFilterRange range = parseHssfFilterRange(filterNameRecord, sheet.getSheetName());
        if (range.lastRow() > maxRow || range.lastCol() > maxCol) {
            throw new UnsupportedOperationException("工作表“" + sheet.getSheetName()
                    + "”的 XLS 自动筛选范围无效");
        }
        if (filterInfo.getNumEntries() != range.colCount()) {
            throw new UnsupportedOperationException("工作表“" + sheet.getSheetName()
                    + "”的 XLS 自动筛选范围与筛选列数不一致，暂不支持安全移动行列");
        }
        List<HssfFilterButton> buttons = new ArrayList<>();
        if (!shapes.isEmpty()) {
            if (shapes.size() != range.colCount()) {
                throw new UnsupportedOperationException("工作表“" + sheet.getSheetName()
                        + "”的 XLS 自动筛选按钮与筛选范围不一致，暂不支持安全移动行列");
            }
            Set<Integer> buttonColumns = new HashSet<>();
            for (HSSFShape shape : shapes) {
                if (!(shape instanceof HSSFSimpleShape simple)
                        || simple.getShapeType() != HSSFSimpleShape.OBJECT_TYPE_COMBO_BOX
                        || !(shape.getAnchor() instanceof HSSFClientAnchor anchor)) {
                    throw new UnsupportedOperationException("工作表“" + sheet.getSheetName()
                            + "”包含图形、图表或图片，暂不支持安全移动行列");
                }
                if (anchor.getRow1() != range.firstRow() || anchor.getRow2() != range.firstRow() + 1
                        || anchor.getCol2() != anchor.getCol1() + 1
                        || anchor.getCol1() < range.firstCol() || anchor.getCol1() > range.lastCol()) {
                    throw new UnsupportedOperationException("工作表“" + sheet.getSheetName()
                            + "”的 XLS 自动筛选按钮位置与筛选范围不一致，暂不支持安全移动行列");
                }
                if (!buttonColumns.add((int) anchor.getCol1())) {
                    throw new UnsupportedOperationException("工作表“" + sheet.getSheetName()
                            + "”的 XLS 自动筛选包含重复的筛选按钮，暂不支持安全移动行列");
                }
                buttons.add(new HssfFilterButton(shape, anchor, anchor.getCol1()));
            }
        }

        AutoFilterRange newRange = transformAutoFilterRange(range, rows, index, count, insert, maxRow, maxCol);
        if (newRange == null) {
            return () -> {
                if (patriarch != null) {
                    for (HssfFilterButton button : buttons) {
                        patriarch.removeShape(button.shape());
                    }
                }
                removeHssfRecord(internal, AutoFilterInfoRecord.sid);
                removeHssfFilterDatabaseName(workbook, internalWorkbook, sheetIndex);
            };
        }

        List<HssfButtonMove> moves = new ArrayList<>();
        Set<Integer> coveredColumns = new HashSet<>();
        if (rows) {
            for (HssfFilterButton button : buttons) {
                moves.add(new HssfButtonMove(button.shape(), button.anchor(), button.column()));
                coveredColumns.add(button.column());
            }
        } else {
            for (HssfFilterButton button : buttons) {
                Integer moved = transformCoordinate(button.column(), index, count, insert);
                moves.add(new HssfButtonMove(button.shape(), button.anchor(), moved));
                if (moved != null) {
                    coveredColumns.add(moved);
                }
            }
        }
        List<Integer> missingColumns = new ArrayList<>();
        if (!buttons.isEmpty()) {
            for (int col = newRange.firstCol(); col <= newRange.lastCol(); col++) {
                if (!coveredColumns.contains(col)) {
                    missingColumns.add(col);
                }
            }
        }
        Method buttonFactory = null;
        if (!missingColumns.isEmpty()) {
            try {
                buttonFactory = HSSFPatriarch.class.getDeclaredMethod("createComboBox", HSSFAnchor.class);
                buttonFactory.setAccessible(true);
            } catch (ReflectiveOperationException | RuntimeException ex) {
                throw new UnsupportedOperationException("工作表“" + sheet.getSheetName()
                        + "”的 XLS 自动筛选范围内插入列需要新增筛选按钮，暂不支持安全移动行列", ex);
            }
        }
        final Method factory = buttonFactory;
        return () -> {
            if (patriarch != null) {
                for (HssfButtonMove move : moves) {
                    if (move.newColumn() == null) {
                        patriarch.removeShape(move.shape());
                        continue;
                    }
                    move.anchor().setRow1(newRange.firstRow());
                    move.anchor().setRow2(newRange.firstRow() + 1);
                    if (!rows) {
                        move.anchor().setCol1(move.newColumn());
                        move.anchor().setCol2(move.newColumn() + 1);
                    }
                }
                for (int col : missingColumns) {
                    HSSFClientAnchor anchor = new HSSFClientAnchor(0, 0, 0, 0,
                            (short) col, newRange.firstRow(), (short) (col + 1), newRange.firstRow() + 1);
                    try {
                        Object created = factory.invoke(patriarch, anchor);
                        if (!(created instanceof HSSFSimpleShape)) {
                            throw new IllegalStateException("XLS 筛选按钮创建失败");
                        }
                    } catch (ReflectiveOperationException ex) {
                        throw new IllegalStateException("XLS 筛选按钮创建失败", ex);
                    }
                }
            }
            filterInfo.setNumEntries((short) newRange.colCount());
            Area3DPtg area = new Area3DPtg(newRange.firstRow(), newRange.lastRow(),
                    newRange.firstCol(), newRange.lastCol(), false, false, false, false, sheetIndex);
            filterNameRecord.setNameDefinition(new Ptg[]{area});
        };
    }

    private static AutoFilterRange parseHssfFilterRange(NameRecord record, String sheetName) {
        Ptg[] tokens = record.getNameDefinition();
        if (tokens == null || tokens.length != 1 || !(tokens[0] instanceof AreaPtgBase area)) {
            throw new UnsupportedOperationException("工作表“" + sheetName
                    + "”的 XLS 自动筛选范围名称无法解析，暂不支持安全移动行列");
        }
        int firstRow = area.getFirstRow();
        int lastRow = area.getLastRow();
        int firstCol = area.getFirstColumn();
        int lastCol = area.getLastColumn();
        if (firstRow < 0 || lastRow < firstRow || firstCol < 0 || lastCol < firstCol) {
            throw new UnsupportedOperationException("工作表“" + sheetName
                    + "”的 XLS 自动筛选范围无效");
        }
        return new AutoFilterRange(firstRow, lastRow, firstCol, lastCol);
    }

    private static void removeHssfRecord(InternalSheet internal, short sid) {
        List<RecordBase> records = internal.getRecords();
        int location = internal.findFirstRecordLocBySid(sid);
        while (location >= 0) {
            records.remove(location);
            location = internal.findFirstRecordLocBySid(sid);
        }
    }

    private static void removeHssfFilterDatabaseName(HSSFWorkbook workbook, InternalWorkbook internalWorkbook,
                                                     int sheetIndex) {
        for (Name name : new ArrayList<>(workbook.getAllNames())) {
            if (isHssfFilterDatabaseName(name) && name.getSheetIndex() == sheetIndex) {
                workbook.removeName(name);
                return;
            }
        }
        NameRecord record = internalWorkbook.getSpecificBuiltinRecord(NameRecord.BUILTIN_FILTER_DB, sheetIndex + 1);
        internalWorkbook.removeBuiltinRecord(NameRecord.BUILTIN_FILTER_DB, sheetIndex + 1);
        if (record != null) {
            internalWorkbook.getWorkbookRecordList().remove(record);
        }
    }

    // ---------------------------------------------------------------------
    // 合并区域
    // ---------------------------------------------------------------------

    private static List<CellRangeAddress> transformMerges(List<CellRangeAddress> merges, boolean rows,
                                                          int index, int count, boolean insert,
                                                          int maxRow, int maxCol) {
        List<CellRangeAddress> result = new ArrayList<>();
        for (CellRangeAddress source : merges) {
            int firstRow = source.getFirstRow();
            int lastRow = source.getLastRow();
            int firstCol = source.getFirstColumn();
            int lastCol = source.getLastColumn();
            if (rows) {
                int[] axis = transformInterval(firstRow, lastRow, index, count, insert);
                if (axis == null) {
                    continue;
                }
                firstRow = axis[0];
                lastRow = axis[1];
            } else {
                int[] axis = transformInterval(firstCol, lastCol, index, count, insert);
                if (axis == null) {
                    continue;
                }
                firstCol = axis[0];
                lastCol = axis[1];
            }
            if (firstRow > maxRow || lastRow > maxRow || firstCol > maxCol || lastCol > maxCol) {
                throw new IllegalArgumentException("移动后的合并区域超出工作表范围: "
                        + firstRow + "," + lastRow + "," + firstCol + "," + lastCol);
            }
            if (firstRow == lastRow && firstCol == lastCol) {
                // 删除后仅剩一个单元格，合并已无意义。
                continue;
            }
            result.add(new CellRangeAddress(firstRow, lastRow, firstCol, lastCol));
        }
        return result;
    }

    private static int[] transformInterval(int first, int last, int index, int count, boolean insert) {
        if (insert) {
            if (last < index) {
                return new int[]{first, last};
            }
            if (first >= index) {
                return new int[]{first + count, last + count};
            }
            // 插入点落在合并区域内部：合并区域扩展以包含新插入的行/列。
            return new int[]{first, last + count};
        }
        int deletedStart = index;
        int deletedEnd = index + count - 1;
        if (last < deletedStart) {
            return new int[]{first, last};
        }
        if (first > deletedEnd) {
            return new int[]{first - count, last - count};
        }
        boolean hasPrefix = first < deletedStart;
        boolean hasSuffix = last > deletedEnd;
        if (!hasPrefix && !hasSuffix) {
            return null;
        }
        if (hasPrefix && hasSuffix) {
            return new int[]{first, last - count};
        }
        if (hasPrefix) {
            return new int[]{first, deletedStart - 1};
        }
        return new int[]{deletedStart, last - count};
    }

    private static void removeAllMergedRegions(Sheet sheet) {
        for (int i = sheet.getNumMergedRegions() - 1; i >= 0; i--) {
            sheet.removeMergedRegion(i);
        }
    }

    private static int maxMergeRow(List<CellRangeAddress> merges) {
        int max = -1;
        for (CellRangeAddress range : merges) {
            max = Math.max(max, range.getLastRow());
        }
        return max;
    }

    private static int maxMergeCol(List<CellRangeAddress> merges) {
        int max = -1;
        for (CellRangeAddress range : merges) {
            max = Math.max(max, range.getLastColumn());
        }
        return max;
    }

    // ---------------------------------------------------------------------
    // 单元格移动（公式由本类统一恢复调整，这里只移动值与样式）
    // ---------------------------------------------------------------------

    private static void shiftRows(Sheet sheet, int index, int count, boolean insert, int lastRow) {
        if (lastRow < index) {
            return;
        }
        if (insert) {
            sheet.shiftRows(index, lastRow, count, false, false);
            return;
        }
        int deletedEnd = index + count - 1;
        int removeEnd = Math.min(lastRow, deletedEnd);
        for (int rowIndex = index; rowIndex <= removeEnd; rowIndex++) {
            Row row = sheet.getRow(rowIndex);
            if (row != null) {
                sheet.removeRow(row);
            }
        }
        int shiftStart = index + count;
        if (shiftStart <= lastRow) {
            sheet.shiftRows(shiftStart, lastRow, -count, false, false);
        }
    }

    private static void shiftColumns(Sheet sheet, int index, int count, boolean insert, int lastCol) {
        if (lastCol < index) {
            return;
        }
        if (insert) {
            sheet.shiftColumns(index, lastCol, count);
            return;
        }
        int deletedEnd = index + count - 1;
        int removeEnd = Math.min(lastCol, deletedEnd);
        for (Row row : sheet) {
            List<Cell> toRemove = null;
            for (Cell cell : row) {
                int column = cell.getColumnIndex();
                if (column >= index && column <= removeEnd) {
                    if (toRemove == null) {
                        toRemove = new ArrayList<>();
                    }
                    toRemove.add(cell);
                }
            }
            if (toRemove != null) {
                for (Cell cell : toRemove) {
                    row.removeCell(cell);
                }
            }
        }
        int shiftStart = index + count;
        if (shiftStart <= lastCol) {
            sheet.shiftColumns(shiftStart, lastCol, -count);
        }
    }

    private static int lastPhysicalRow(Sheet sheet) {
        return sheet.getPhysicalNumberOfRows() == 0 ? -1 : sheet.getLastRowNum();
    }

    private static int lastCellColumn(Sheet sheet) {
        int max = -1;
        for (Row row : sheet) {
            int last = row.getLastCellNum();
            if (last > 0) {
                max = Math.max(max, last - 1);
            }
        }
        return max;
    }

    // ---------------------------------------------------------------------
    // 行高、隐藏、行样式、大纲等行元数据
    // ---------------------------------------------------------------------

    private interface RowMeta {
        int row();
    }

    private record XssfRowMeta(int row,
                               boolean htSet, double ht,
                               boolean customHeightSet, boolean customHeight,
                               boolean hiddenSet, boolean hidden,
                               boolean outlineSet, short outlineLevel,
                               boolean collapsedSet, boolean collapsed,
                               boolean styleSet, long style,
                               boolean customFormatSet, boolean customFormat,
                               boolean thickTopSet, boolean thickTop,
                               boolean thickBotSet, boolean thickBot,
                               boolean phSet, boolean ph) implements RowMeta {
        boolean hasNonDefault() {
            return htSet || customHeight || hidden || outlineLevel > 0 || collapsed
                    || (styleSet && style != 0) || customFormat
                    || thickTop || thickBot || ph;
        }
    }

    private record HssfRowMeta(int row, short height, boolean zeroHeight, short outlineLevel,
                               boolean collapsed, short xfIndex, boolean formatted,
                               boolean badFontHeight) implements RowMeta {
        boolean hasNonDefault(short defaultHeight) {
            return height != defaultHeight || zeroHeight || outlineLevel > 0 || collapsed
                    || xfIndex != HSSF_DEFAULT_XF || formatted || badFontHeight;
        }
    }

    private static List<RowMeta> captureRowMetas(Sheet sheet) {
        List<RowMeta> result = new ArrayList<>();
        if (sheet instanceof XSSFSheet xs) {
            for (Row row : xs) {
                CTRow ct = ((XSSFRow) row).getCTRow();
                XssfRowMeta meta = new XssfRowMeta(
                        row.getRowNum(),
                        ct.isSetHt(), ct.isSetHt() ? ct.getHt() : 0,
                        ct.isSetCustomHeight(), ct.getCustomHeight(),
                        ct.isSetHidden(), ct.getHidden(),
                        ct.isSetOutlineLevel(), ct.getOutlineLevel(),
                        ct.isSetCollapsed(), ct.getCollapsed(),
                        ct.isSetS(), ct.isSetS() ? ct.getS() : 0,
                        ct.isSetCustomFormat(), ct.getCustomFormat(),
                        ct.isSetThickTop(), ct.getThickTop(),
                        ct.isSetThickBot(), ct.getThickBot(),
                        ct.isSetPh(), ct.getPh());
                if (meta.hasNonDefault()) {
                    result.add(meta);
                }
            }
        } else if (sheet instanceof HSSFSheet hs) {
            short defaultHeight = sheet.getDefaultRowHeight();
            InternalSheet internal = hs.getSheet();
            for (Row row : hs) {
                RowRecord rr = internal.getRow(row.getRowNum());
                if (rr == null) {
                    continue;
                }
                HssfRowMeta meta = new HssfRowMeta(row.getRowNum(), rr.getHeight(), rr.getZeroHeight(),
                        rr.getOutlineLevel(), rr.getColapsed(), rr.getXFIndex(), rr.getFormatted(),
                        rr.getBadFontHeight());
                if (meta.hasNonDefault(defaultHeight)) {
                    result.add(meta);
                }
            }
        }
        return result;
    }

    private static void restoreRowMetas(Sheet sheet, List<RowMeta> metas, boolean rows,
                                        int index, int count, boolean insert, int oldLastRow, int maxRow) {
        if (!rows || oldLastRow < index) {
            return;
        }
        int affectedEnd = insert ? (int) Math.min(maxRow, (long) oldLastRow + count)
                : Math.min(maxRow, oldLastRow);
        for (int r = index; r <= affectedEnd; r++) {
            Row row = sheet.getRow(r);
            if (row != null) {
                clearRowMeta(sheet, row);
            }
        }

        Set<Integer> appliedRows = new HashSet<>();
        for (RowMeta base : metas) {
            int oldRow = base.row();
            int newRow;
            if (insert) {
                if (oldRow < index) {
                    continue;
                }
                newRow = oldRow + count;
            } else {
                if (oldRow < index) {
                    continue;
                }
                if (oldRow < index + count) {
                    continue;
                }
                newRow = oldRow - count;
            }
            if (newRow > maxRow) {
                continue;
            }
            applyRowMeta(sheet, newRow, base);
            appliedRows.add(newRow);
        }

        for (int r = index; r <= affectedEnd; r++) {
            Row row = sheet.getRow(r);
            if (row != null && row.getPhysicalNumberOfCells() == 0 && !appliedRows.contains(r)) {
                sheet.removeRow(row);
            }
        }
    }

    private static void clearRowMeta(Sheet sheet, Row row) {
        if (sheet instanceof XSSFSheet && row instanceof XSSFRow xr) {
            CTRow ct = xr.getCTRow();
            if (ct.isSetHt()) ct.unsetHt();
            if (ct.isSetCustomHeight()) ct.unsetCustomHeight();
            if (ct.isSetHidden()) ct.unsetHidden();
            if (ct.isSetOutlineLevel()) ct.unsetOutlineLevel();
            if (ct.isSetCollapsed()) ct.unsetCollapsed();
            if (ct.isSetS()) ct.unsetS();
            if (ct.isSetCustomFormat()) ct.unsetCustomFormat();
            if (ct.isSetThickTop()) ct.unsetThickTop();
            if (ct.isSetThickBot()) ct.unsetThickBot();
            if (ct.isSetPh()) ct.unsetPh();
        } else if (sheet instanceof HSSFSheet hs) {
            RowRecord rr = hs.getSheet().getRow(row.getRowNum());
            if (rr != null) {
                rr.setHeight(sheet.getDefaultRowHeight());
                rr.setZeroHeight(false);
                rr.setOutlineLevel((short) 0);
                rr.setColapsed(false);
                rr.setXFIndex(HSSF_DEFAULT_XF);
                rr.setFormatted(false);
                rr.setBadFontHeight(false);
            }
        }
    }

    private static void applyRowMeta(Sheet sheet, int rowIndex, RowMeta base) {
        Row row = sheet.getRow(rowIndex);
        if (row == null) {
            row = sheet.createRow(rowIndex);
        }
        if (sheet instanceof XSSFSheet && base instanceof XssfRowMeta meta && row instanceof XSSFRow xr) {
            CTRow ct = xr.getCTRow();
            if (meta.htSet()) {
                ct.setHt(meta.ht());
            }
            if (meta.customHeightSet()) {
                ct.setCustomHeight(meta.customHeight());
            }
            if (meta.hiddenSet()) {
                ct.setHidden(meta.hidden());
            }
            if (meta.outlineSet()) {
                ct.setOutlineLevel(meta.outlineLevel());
            }
            if (meta.collapsedSet()) {
                ct.setCollapsed(meta.collapsed());
            }
            if (meta.styleSet()) {
                ct.setS(meta.style());
            }
            if (meta.customFormatSet()) {
                ct.setCustomFormat(meta.customFormat());
            }
            if (meta.thickTopSet()) {
                ct.setThickTop(meta.thickTop());
            }
            if (meta.thickBotSet()) {
                ct.setThickBot(meta.thickBot());
            }
            if (meta.phSet()) {
                ct.setPh(meta.ph());
            }
        } else if (sheet instanceof HSSFSheet hs && base instanceof HssfRowMeta meta) {
            RowRecord rr = hs.getSheet().getRow(rowIndex);
            if (rr == null) {
                rr = hs.getSheet().getRow(((HSSFRow) row).getRowNum());
            }
            if (rr != null) {
                rr.setHeight(meta.height());
                rr.setZeroHeight(meta.zeroHeight());
                rr.setOutlineLevel(meta.outlineLevel());
                rr.setColapsed(meta.collapsed());
                rr.setXFIndex(meta.xfIndex());
                rr.setFormatted(meta.formatted());
                rr.setBadFontHeight(meta.badFontHeight());
            }
        }
    }

    // ---------------------------------------------------------------------
    // 列宽、隐藏、默认样式、大纲等列元数据
    // ---------------------------------------------------------------------

    private interface ColumnPlan {
        int maxOriginalColumn();

        void apply(Sheet sheet);
    }

    private record XssfColMeta(boolean widthSet, double width,
                               boolean styleSet, long style,
                               boolean hidden, boolean hiddenSet,
                               boolean bestFit, boolean bestFitSet,
                               boolean customWidth, boolean customWidthSet,
                               boolean phonetic, boolean phoneticSet,
                               short outlineLevel, boolean outlineSet,
                               boolean collapsed, boolean collapsedSet) {
    }

    private record XssfColRange(int first, int last, XssfColMeta meta) {
    }

    private record HssfColMeta(int width, short xfIndex, boolean hidden,
                               short outlineLevel, boolean collapsed) {
    }

    private record HssfColRange(int first, int last, HssfColMeta meta) {
    }

    private static ColumnPlan captureColumnPlan(Sheet sheet, boolean rows, int index, int count,
                                                boolean insert, int maxCol) {
        if (sheet instanceof XSSFSheet xs) {
            return planXssfColumns(xs, rows, index, count, insert, maxCol);
        }
        if (sheet instanceof HSSFSheet hs) {
            return planHssfColumns(hs, rows, index, count, insert, maxCol);
        }
        throw new UnsupportedOperationException("仅支持 .xls 与 .xlsx 工作簿");
    }

    private static ColumnPlan planXssfColumns(XSSFSheet sheet, boolean rows, int index, int count,
                                              boolean insert, int maxCol) {
        TreeMap<Integer, XssfColMeta> columns = new TreeMap<>();
        int maxOriginal = -1;
        for (CTCols cols : sheet.getCTWorksheet().getColsArray()) {
            for (CTCol col : cols.getColList()) {
                int first = (int) col.getMin() - 1;
                int last = (int) col.getMax() - 1;
                XssfColMeta meta = new XssfColMeta(
                        col.isSetWidth(), col.getWidth(),
                        col.isSetStyle(), col.getStyle(),
                        col.getHidden(), col.isSetHidden(),
                        col.getBestFit(), col.isSetBestFit(),
                        col.getCustomWidth(), col.isSetCustomWidth(),
                        col.getPhonetic(), col.isSetPhonetic(),
                        col.getOutlineLevel(), col.isSetOutlineLevel(),
                        col.getCollapsed(), col.isSetCollapsed());
                for (int c = Math.max(0, first); c <= Math.min(maxCol, last); c++) {
                    columns.put(c, meta);
                    maxOriginal = Math.max(maxOriginal, c);
                }
            }
        }
        TreeMap<Integer, XssfColMeta> shifted = new TreeMap<>();
        for (Map.Entry<Integer, XssfColMeta> entry : columns.entrySet()) {
            int c = entry.getKey();
            if (!rows) {
                if (insert) {
                    if (c >= index) {
                        c += count;
                    }
                } else {
                    if (c >= index && c < index + count) {
                        continue;
                    }
                    if (c >= index + count) {
                        c -= count;
                    }
                }
                if (c > maxCol) {
                    throw new IllegalArgumentException("插入后将超出工作表最大列数 " + (maxCol + 1));
                }
            }
            shifted.put(c, entry.getValue());
        }
        List<XssfColRange> ranges = new ArrayList<>();
        for (Map.Entry<Integer, XssfColMeta> entry : shifted.entrySet()) {
            int c = entry.getKey();
            XssfColMeta meta = entry.getValue();
            if (!ranges.isEmpty()) {
                XssfColRange previous = ranges.get(ranges.size() - 1);
                if (previous.last() + 1 == c && previous.meta().equals(meta)) {
                    ranges.set(ranges.size() - 1, new XssfColRange(previous.first(), c, meta));
                    continue;
                }
            }
            ranges.add(new XssfColRange(c, c, meta));
        }
        final int maxOrig = maxOriginal;
        return new ColumnPlan() {
            @Override
            public int maxOriginalColumn() {
                return maxOrig;
            }

            @Override
            public void apply(Sheet s) {
                XSSFSheet xs = (XSSFSheet) s;
                xs.getCTWorksheet().setColsArray(new CTCols[0]);
                if (ranges.isEmpty()) {
                    return;
                }
                CTCols cols = xs.getCTWorksheet().addNewCols();
                for (XssfColRange range : ranges) {
                    CTCol col = cols.addNewCol();
                    col.setMin(range.first() + 1L);
                    col.setMax(range.last() + 1L);
                    XssfColMeta meta = range.meta();
                    if (meta.widthSet()) {
                        col.setWidth(meta.width());
                    }
                    if (meta.styleSet()) {
                        col.setStyle(meta.style());
                    }
                    if (meta.hiddenSet()) {
                        col.setHidden(meta.hidden());
                    }
                    if (meta.bestFitSet()) {
                        col.setBestFit(meta.bestFit());
                    }
                    if (meta.customWidthSet()) {
                        col.setCustomWidth(meta.customWidth());
                    }
                    if (meta.phoneticSet()) {
                        col.setPhonetic(meta.phonetic());
                    }
                    if (meta.outlineSet()) {
                        col.setOutlineLevel(meta.outlineLevel());
                    }
                    if (meta.collapsedSet()) {
                        col.setCollapsed(meta.collapsed());
                    }
                }
            }
        };
    }

    private static ColumnPlan planHssfColumns(HSSFSheet sheet, boolean rows, int index, int count,
                                              boolean insert, int maxCol) {
        InternalSheet internal = sheet.getSheet();
        ColumnInfoRecordsAggregate aggregate = hssfColumnInfos(internal);
        TreeMap<Integer, HssfColMeta> columns = new TreeMap<>();
        int maxOriginal = -1;
        for (int c = 0; c <= maxCol; c++) {
            ColumnInfoRecord record = aggregate.findColumnInfo(c);
            if (record == null) {
                continue;
            }
            int first = record.getFirstColumn();
            int last = Math.min(maxCol, record.getLastColumn());
            HssfColMeta meta = new HssfColMeta(record.getColumnWidth(), (short) record.getXFIndex(),
                    record.getHidden(), (short) record.getOutlineLevel(), record.getCollapsed());
            for (int x = Math.max(0, first); x <= last; x++) {
                columns.put(x, meta);
                maxOriginal = Math.max(maxOriginal, x);
            }
            c = Math.max(c, record.getLastColumn());
        }
        TreeMap<Integer, HssfColMeta> shifted = new TreeMap<>();
        for (Map.Entry<Integer, HssfColMeta> entry : columns.entrySet()) {
            int c = entry.getKey();
            if (!rows) {
                if (insert) {
                    if (c >= index) {
                        c += count;
                    }
                } else {
                    if (c >= index && c < index + count) {
                        continue;
                    }
                    if (c >= index + count) {
                        c -= count;
                    }
                }
                if (c > maxCol) {
                    throw new IllegalArgumentException("插入后将超出工作表最大列数 " + (maxCol + 1));
                }
            }
            shifted.put(c, entry.getValue());
        }
        List<HssfColRange> ranges = new ArrayList<>();
        for (Map.Entry<Integer, HssfColMeta> entry : shifted.entrySet()) {
            int c = entry.getKey();
            HssfColMeta meta = entry.getValue();
            if (!ranges.isEmpty()) {
                HssfColRange previous = ranges.get(ranges.size() - 1);
                if (previous.last() + 1 == c && previous.meta().equals(meta)) {
                    ranges.set(ranges.size() - 1, new HssfColRange(previous.first(), c, meta));
                    continue;
                }
            }
            ranges.add(new HssfColRange(c, c, meta));
        }
        final int maxOrig = maxOriginal;
        return new ColumnPlan() {
            @Override
            public int maxOriginalColumn() {
                return maxOrig;
            }

            @Override
            public void apply(Sheet s) {
                HSSFSheet hs = (HSSFSheet) s;
                ColumnInfoRecordsAggregate aggregate = hssfColumnInfos(hs.getSheet());
                List<ColumnInfoRecord> target = hssfColumnRecords(aggregate);
                target.clear();
                for (HssfColRange range : ranges) {
                    ColumnInfoRecord record = new ColumnInfoRecord();
                    record.setFirstColumn(range.first());
                    record.setLastColumn(range.last());
                    HssfColMeta meta = range.meta();
                    record.setColumnWidth(meta.width());
                    record.setXFIndex(meta.xfIndex());
                    record.setHidden(meta.hidden());
                    record.setOutlineLevel(meta.outlineLevel());
                    record.setCollapsed(meta.collapsed());
                    target.add(record);
                }
            }
        };
    }

    private static ColumnInfoRecordsAggregate hssfColumnInfos(InternalSheet internal) {
        try {
            Field field = InternalSheet.class.getDeclaredField("_columnInfos");
            field.setAccessible(true);
            return (ColumnInfoRecordsAggregate) field.get(internal);
        } catch (ReflectiveOperationException | RuntimeException ex) {
            throw new IllegalStateException("无法读取 XLS 列格式信息", ex);
        }
    }

    @SuppressWarnings("unchecked")
    private static List<ColumnInfoRecord> hssfColumnRecords(ColumnInfoRecordsAggregate aggregate) {
        try {
            Field field = ColumnInfoRecordsAggregate.class.getDeclaredField("records");
            field.setAccessible(true);
            return (List<ColumnInfoRecord>) field.get(aggregate);
        } catch (ReflectiveOperationException | RuntimeException ex) {
            throw new IllegalStateException("无法更新 XLS 列格式信息", ex);
        }
    }

    // ---------------------------------------------------------------------
    // 公式快照、调整与恢复
    // ---------------------------------------------------------------------

    private record FormulaSnapshot(int sheetIndex, int row, int column, String formula) {
    }

    private record FormulaUpdate(int sheetIndex, int row, int column, String formula) {
    }

    private static List<FormulaSnapshot> captureFormulas(Workbook workbook) {
        List<FormulaSnapshot> result = new ArrayList<>();
        for (int sheetIndex = 0; sheetIndex < workbook.getNumberOfSheets(); sheetIndex++) {
            Sheet sheet = workbook.getSheetAt(sheetIndex);
            String sheetName = sheet.getSheetName();
            for (Row row : sheet) {
                for (Cell cell : row) {
                    if (cell.getCellType() != CellType.FORMULA) {
                        continue;
                    }
                    String address = new CellReference(cell.getRowIndex(), cell.getColumnIndex()).formatAsString();
                    if (cell.isPartOfArrayFormulaGroup()) {
                        throw new UnsupportedOperationException("工作表“" + sheetName + "”的单元格 " + address
                                + " 属于数组公式，暂不支持安全移动行列");
                    }
                    if (cell instanceof XSSFCell xc) {
                        if (xc.getCTCell().isSetF()) {
                            CTCellFormula formula = xc.getCTCell().getF();
                            if (formula.getT() == STCellFormulaType.DATA_TABLE) {
                                throw new UnsupportedOperationException("工作表“" + sheetName + "”的单元格 " + address
                                        + " 属于数据表公式，暂不支持安全移动行列");
                            }
                        }
                    }
                    String formula = cell.getCellFormula();
                    if (formula == null || formula.trim().isEmpty()) {
                        throw new UnsupportedOperationException("工作表“" + sheetName + "”的单元格 " + address
                                + " 缺少可解析的公式内容，暂不支持安全移动行列");
                    }
                    result.add(new FormulaSnapshot(sheetIndex, cell.getRowIndex(), cell.getColumnIndex(), formula));
                }
            }
        }
        return result;
    }

    private static List<FormulaUpdate> adjustFormulas(Workbook workbook, List<FormulaSnapshot> snapshots,
                                                      int targetSheetIndex, boolean rows, int index,
                                                      int count, boolean insert, int maxRow, int maxCol) {
        org.apache.poi.ss.formula.FormulaParsingWorkbook parsingWorkbook;
        if (workbook instanceof XSSFWorkbook xwb) {
            parsingWorkbook = XSSFEvaluationWorkbook.create(xwb);
        } else if (workbook instanceof HSSFWorkbook hwb) {
            parsingWorkbook = HSSFEvaluationWorkbook.create(hwb);
        } else {
            throw new UnsupportedOperationException("仅支持 .xls 与 .xlsx 工作簿");
        }
        FormulaRenderingWorkbook renderingWorkbook = (FormulaRenderingWorkbook) parsingWorkbook;
        SpreadsheetVersion version = workbook.getSpreadsheetVersion();
        String targetSheetName = workbook.getSheetName(targetSheetIndex);
        int targetExternIndex = parsingWorkbook.getExternalSheetIndex(targetSheetName);

        boolean deleteToEnd = !insert
                && (long) index + count == (long) (rows ? maxRow : maxCol) + 1;
        int rowShiftEnd = deleteToEnd && rows ? maxRow + count : maxRow;
        int colShiftEnd = deleteToEnd && !rows ? maxCol + count : maxCol;
        FormulaShifter shifter;
        if (rows) {
            shifter = insert
                    ? FormulaShifter.createForRowShift(targetExternIndex, targetSheetName, index, maxRow, count, version)
                    : FormulaShifter.createForRowShift(targetExternIndex, targetSheetName, index + count, rowShiftEnd, -count, version);
        } else {
            shifter = insert
                    ? FormulaShifter.createForColumnShift(targetExternIndex, targetSheetName, index, maxCol, count, version)
                    : FormulaShifter.createForColumnShift(targetExternIndex, targetSheetName, index + count, colShiftEnd, -count, version);
        }

        List<FormulaUpdate> updates = new ArrayList<>();
        for (FormulaSnapshot snapshot : snapshots) {
            int newRow = snapshot.row();
            int newColumn = snapshot.column();
            if (snapshot.sheetIndex() == targetSheetIndex) {
                if (rows) {
                    if (insert) {
                        if (newRow >= index) {
                            newRow += count;
                        }
                    } else {
                        if (newRow >= index && newRow < index + count) {
                            continue; // 公式所在的整行被删除
                        }
                        if (newRow >= index + count) {
                            newRow -= count;
                        }
                    }
                } else {
                    if (insert) {
                        if (newColumn >= index) {
                            newColumn += count;
                        }
                    } else {
                        if (newColumn >= index && newColumn < index + count) {
                            continue; // 公式所在的整列被删除
                        }
                        if (newColumn >= index + count) {
                            newColumn -= count;
                        }
                    }
                }
            }
            String sheetName = workbook.getSheetName(snapshot.sheetIndex());
            String address = new CellReference(snapshot.row(), snapshot.column()).formatAsString();
            String context = "工作表“" + sheetName + "” " + address + " 的公式 " + snapshot.formula();
            Ptg[] tokens;
            try {
                tokens = FormulaParser.parse(snapshot.formula(), parsingWorkbook, FormulaType.CELL,
                        snapshot.sheetIndex(), snapshot.row());
            } catch (RuntimeException ex) {
                throw new IllegalStateException("无法解析" + context, ex);
            }

            int formulaSheetExtern = parsingWorkbook.getExternalSheetIndex(sheetName);

            // 整列/整行引用在对应方向的插入删除中保持完整范围，不能被 FormulaShifter 扩展到上限之外。
            List<Integer> preservedIndexes = new ArrayList<>();
            List<Ptg> preservedCopies = new ArrayList<>();
            // 删除到工作表末尾时，FormulaShifter 会保留跨越删除尾部起始的区域而不收缩，这里记录后修正。
            List<int[]> tailAreas = new ArrayList<>();
            for (int i = 0; i < tokens.length; i++) {
                Ptg token = tokens[i];
                if (token instanceof AreaPtgBase area) {
                    boolean fullColumn = rows && area.getFirstRow() == 0 && area.getLastRow() == maxRow
                            && !area.isFirstRowRelative() && !area.isLastRowRelative();
                    boolean fullRow = !rows && area.getFirstColumn() == 0 && area.getLastColumn() == maxCol
                            && !area.isFirstColRelative() && !area.isLastColRelative();
                    if (fullColumn || fullRow) {
                        preservedIndexes.add(i);
                        preservedCopies.add(token.copy());
                    } else if (deleteToEnd && isTargetArea(area, formulaSheetExtern, targetExternIndex, targetSheetName)) {
                        int firstAxis = rows ? area.getFirstRow() : area.getFirstColumn();
                        int lastAxis = rows ? area.getLastRow() : area.getLastColumn();
                        if (firstAxis < index && lastAxis >= index) {
                            tailAreas.add(new int[]{i});
                        }
                    }
                }
            }

            boolean changed;
            try {
                changed = shifter.adjustFormula(tokens, formulaSheetExtern);
            } catch (RuntimeException ex) {
                throw new IllegalStateException("无法调整" + context, ex);
            }
            Set<Integer> preservedSet = new HashSet<>(preservedIndexes);
            for (int[] tailArea : tailAreas) {
                int tokenIndex = tailArea[0];
                if (preservedSet.contains(tokenIndex)) {
                    continue;
                }
                Ptg token = tokens[tokenIndex];
                if (token instanceof AreaPtgBase area) {
                    if (rows) {
                        area.setLastRow(index - 1);
                    } else {
                        area.setLastColumn(index - 1);
                    }
                    changed = true;
                }
            }
            for (int i = 0; i < preservedIndexes.size(); i++) {
                tokens[preservedIndexes.get(i)] = preservedCopies.get(i);
                changed = true;
            }
            validateTokens(tokens, context, maxRow, maxCol);
            String adjusted = changed ? FormulaRenderer.toFormulaString(renderingWorkbook, tokens) : snapshot.formula();
            updates.add(new FormulaUpdate(snapshot.sheetIndex(), newRow, newColumn, adjusted));
        }
        return updates;
    }


    private static boolean isTargetArea(AreaPtgBase area, int formulaSheetExtern,
                                        int targetExtern, String targetSheetName) {
        if (area instanceof Area3DPtg area3d) {
            return area3d.getExternSheetIndex() == targetExtern;
        }
        if (area instanceof Area3DPxg area3d) {
            if (area3d.getExternalWorkbookNumber() > 0) {
                return false;
            }
            if (area3d.getLastSheetName() != null && area3d.getSheetName() != null
                    && !area3d.getLastSheetName().equalsIgnoreCase(area3d.getSheetName())) {
                return false;
            }
            return area3d.getSheetName() != null
                    && area3d.getSheetName().equalsIgnoreCase(targetSheetName);
        }
        return formulaSheetExtern == targetExtern;
    }

    private static void validateTokens(Ptg[] tokens, String context, int maxRow, int maxCol) {
        for (Ptg token : tokens) {
            if (token instanceof NamePtg || token instanceof NameXPtg || token instanceof NameXPxg) {
                throw new UnsupportedOperationException("包含名称引用，暂不支持安全移动行列: " + context);
            }
            if (token instanceof Ref3DPxg ref3d) {
                if (ref3d.getExternalWorkbookNumber() > 0) {
                    throw new UnsupportedOperationException("包含外部工作簿引用，暂不支持安全移动行列: " + context);
                }
            }
            if (token instanceof Area3DPxg area3d) {
                if (area3d.getExternalWorkbookNumber() > 0) {
                    throw new UnsupportedOperationException("包含外部工作簿引用，暂不支持安全移动行列: " + context);
                }
                if (area3d.getLastSheetName() != null && area3d.getSheetName() != null
                        && !area3d.getLastSheetName().equalsIgnoreCase(area3d.getSheetName())) {
                    throw new UnsupportedOperationException("包含跨多张工作表的 3D 引用，暂不支持安全移动行列: " + context);
                }
            }
            if (token instanceof RefPtgBase ref) {
                checkCoordinate(ref.getRow(), ref.getColumn(), maxRow, maxCol, context);
            } else if (token instanceof AreaPtgBase area) {
                checkCoordinate(area.getFirstRow(), area.getFirstColumn(), maxRow, maxCol, context);
                checkCoordinate(area.getLastRow(), area.getLastColumn(), maxRow, maxCol, context);
            }
        }
    }

    private static void checkCoordinate(int row, int column, int maxRow, int maxCol, String context) {
        if (row < 0 || row > maxRow || column < 0 || column > maxCol) {
            throw new IllegalArgumentException("调整后的公式引用超出工作表行列上限，无法执行: " + context);
        }
    }

    private static void applyFormulas(Workbook workbook, List<FormulaUpdate> updates) {
        for (FormulaUpdate update : updates) {
            Sheet sheet = workbook.getSheetAt(update.sheetIndex());
            Row row = sheet.getRow(update.row());
            if (row == null) {
                row = sheet.createRow(update.row());
            }
            Cell cell = row.getCell(update.column());
            if (cell != null && cell.getCellType() == CellType.FORMULA) {
                String current;
                try {
                    current = cell.getCellFormula();
                } catch (RuntimeException ex) {
                    current = null;
                }
                if (update.formula().equals(current)) {
                    continue;
                }
            } else if (cell == null) {
                cell = row.createCell(update.column());
            }
            try {
                cell.setCellFormula(update.formula());
            } catch (RuntimeException ex) {
                throw new IllegalStateException("恢复公式失败（工作表“" + sheet.getSheetName() + "” "
                        + new CellReference(update.row(), update.column()).formatAsString() + "）："
                        + update.formula(), ex);
            }
        }
    }
}
