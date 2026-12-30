package com.csuftt.xlseditor;

import org.apache.poi.hssf.record.AutoFilterInfoRecord;
import org.apache.poi.hssf.usermodel.HSSFFont;
import org.apache.poi.hssf.usermodel.HSSFPatriarch;
import org.apache.poi.hssf.usermodel.HSSFShape;
import org.apache.poi.hssf.usermodel.HSSFSimpleShape;
import org.apache.poi.hssf.usermodel.HSSFSheet;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.hssf.util.HSSFColor;
import org.apache.poi.poifs.filesystem.DirectoryNode;
import org.apache.poi.poifs.filesystem.Entry;
import org.apache.poi.poifs.filesystem.POIFSFileSystem;
import org.apache.poi.ss.formula.FormulaParser;
import org.apache.poi.ss.formula.FormulaParsingWorkbook;
import org.apache.poi.ss.formula.FormulaType;
import org.apache.poi.ss.formula.ptg.Area3DPtg;
import org.apache.poi.ss.formula.ptg.Area3DPxg;
import org.apache.poi.ss.formula.ptg.Ptg;
import org.apache.poi.ss.formula.ptg.Ref3DPtg;
import org.apache.poi.ss.formula.ptg.Ref3DPxg;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.Name;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.Date1904Support;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.FormulaError;
import org.apache.poi.ss.usermodel.FormulaEvaluator;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.VerticalAlignment;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.PaneInformation;
import org.apache.poi.xssf.usermodel.XSSFColor;
import org.apache.poi.xssf.usermodel.XSSFFont;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import javax.swing.SwingConstants;
import java.awt.Color;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.security.MessageDigest;
import java.security.NoSuchAlgorithmException;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.util.ArrayList;
import java.util.Collections;
import java.util.Enumeration;
import java.util.IdentityHashMap;
import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Set;
import java.util.zip.ZipEntry;
import java.util.zip.ZipFile;

/** Owns a POI workbook and all layout/style metadata for one editor instance. */
public final class WorkbookService implements AutoCloseable {
    public static final class ExternalModificationException extends IOException {
        public ExternalModificationException(String message) { super(message); }
        public ExternalModificationException(String message, Throwable cause) { super(message, cause); }
    }

    public record SheetInfo(int index, String name, boolean hidden, int rows, int columns,
                            int frozenRows, int frozenColumns) { }

    public record CellWrapState(int row, int column, boolean wrapText) { }

    public record MergedRange(int firstRow, int lastRow, int firstColumn, int lastColumn) {
        public boolean contains(int row, int column) {
            return row >= firstRow && row <= lastRow && column >= firstColumn && column <= lastColumn;
        }
        public boolean isAnchor(int row, int column) {
            return row == firstRow && column == firstColumn;
        }
        public boolean isCovered(int row, int column) {
            return contains(row, column) && !isAnchor(row, column);
        }
        public int rowSpan() { return lastRow - firstRow + 1; }
        public int columnSpan() { return lastColumn - firstColumn + 1; }
    }

    private static final class SheetMeta {
        final int index;
        final String name;
        final boolean hidden;
        int rows;
        int columns;
        final int frozenRows;
        final int frozenColumns;
        final List<MergedRange> merged;
        final Map<Long, MergedRange> byAnchor = new LinkedHashMap<>();
        final Map<Long, MergedRange> byCell = new LinkedHashMap<>();

        SheetMeta(int index, String name, boolean hidden, int rows, int columns,
                  int frozenRows, int frozenColumns, List<MergedRange> merged) {
            this.index = index;
            this.name = name;
            this.hidden = hidden;
            this.rows = rows;
            this.columns = columns;
            this.frozenRows = frozenRows;
            this.frozenColumns = frozenColumns;
            this.merged = List.copyOf(merged);
            for (MergedRange range : merged) {
                byAnchor.put(cellKey(range.firstRow(), range.firstColumn()), range);
                for (int r = range.firstRow(); r <= range.lastRow(); r++) {
                    for (int c = range.firstColumn(); c <= range.lastColumn(); c++) {
                        byCell.put(cellKey(r, c), range);
                    }
                }
            }
        }
    }

    private final Path source;
    private Workbook workbook;
    private FormulaEvaluator evaluator;
    private final DataFormatter formatter = new DataFormatter();
    private final List<SheetMeta> sheets = new ArrayList<>();
    private final List<String> readOnlyReasons = new ArrayList<>();
    private final IdentityHashMap<CellStyle, IdentityHashMap<Boolean, CellStyle>> wrapStyleVariants =
            new IdentityHashMap<>();
    private final IdentityHashMap<CellStyle, CellStyle> wrapStyleOrigins = new IdentityHashMap<>();
    private FileFingerprint baseline;
    private boolean closed;

    private WorkbookService(Path source, Workbook workbook) {
        this.source = source;
        this.workbook = workbook;
        formatter.setUseCachedValuesForFormulaCells(true);
        this.evaluator = workbook.getCreationHelper().createFormulaEvaluator();
    }

    public static WorkbookService open(Path path) throws IOException {
        FileFingerprint baseline = FileFingerprint.capture(path);
        Workbook workbook;
        try (InputStream input = Files.newInputStream(path)) {
            workbook = WorkbookFactory.create(input);
        } catch (org.apache.poi.EncryptedDocumentException ex) {
            throw new IOException("工作簿已加密或受密码保护，暂不支持打开", ex);
        } catch (IOException | RuntimeException ex) {
            throw new IOException("无法读取工作簿: " + path.getFileName(), ex);
        }
        WorkbookService service = new WorkbookService(path, workbook);
        service.baseline = baseline;
        try {
            service.rebuildMetadata();
            service.readOnlyReasons.addAll(detectUnsupportedFeatures(path, workbook));
            if (service.changedOnDisk()) throw new IOException("工作簿在读取期间发生变化，请重新加载");
            return service;
        } catch (IOException | RuntimeException ex) {
            service.close();
            throw ex;
        }
    }

    private static long cellKey(int row, int column) {
        return (((long) row) << 32) ^ (column & 0xffffffffL);
    }

    public synchronized int maxRows() { return workbook.getSpreadsheetVersion().getMaxRows(); }
    public synchronized int maxColumns() { return workbook.getSpreadsheetVersion().getMaxColumns(); }
    public synchronized int usedRows(int sheetIndex) { return sheets.get(sheetIndex).rows; }
    public synchronized int usedColumns(int sheetIndex) { return sheets.get(sheetIndex).columns; }

    private void noteWrittenCell(int sheet, int row, int column) {
        SheetMeta meta = sheets.get(sheet);
        meta.rows = Math.max(meta.rows, row + 1);
        meta.columns = Math.max(meta.columns, column + 1);
        evaluator = workbook.getCreationHelper().createFormulaEvaluator();
    }

    private void rebuildMetadata() {
        sheets.clear();
        for (int i = 0; i < workbook.getNumberOfSheets(); i++) {
            Sheet sheet = workbook.getSheetAt(i);
            List<MergedRange> merged = new ArrayList<>();
            for (CellRangeAddress range : sheet.getMergedRegions()) {
                merged.add(new MergedRange(range.getFirstRow(), range.getLastRow(),
                        range.getFirstColumn(), range.getLastColumn()));
            }
            int rows = Math.max(1, sheet.getLastRowNum() + 1);
            int columns = 1;
            for (Row row : sheet) {
                columns = Math.max(columns, row.getLastCellNum());
            }
            for (MergedRange range : merged) {
                rows = Math.max(rows, range.lastRow() + 1);
                columns = Math.max(columns, range.lastColumn() + 1);
            }
            int frozenRows = 0;
            int frozenColumns = 0;
            PaneInformation pane = paneInformation(sheet);
            if (pane != null && pane.isFreezePane()) {
                frozenRows = Math.max(0, pane.getHorizontalSplitPosition());
                frozenColumns = Math.max(0, pane.getVerticalSplitPosition());
            }
            sheets.add(new SheetMeta(i, workbook.getSheetName(i),
                    workbook.isSheetHidden(i) || workbook.isSheetVeryHidden(i),
                    rows, columns, frozenRows, frozenColumns, merged));
        }
    }

    private static PaneInformation paneInformation(Sheet sheet) {
        if (sheet instanceof XSSFSheet xs) return xs.getPaneInformation();
        if (sheet instanceof HSSFSheet hs) return hs.getPaneInformation();
        return null;
    }

    private static boolean hasUnsupportedDrawing(Sheet sheet, org.apache.poi.ss.usermodel.Drawing<?> drawing) {
        if (sheet instanceof HSSFSheet hs
                && hs.getSheet().findFirstRecordBySid(AutoFilterInfoRecord.sid) != null
                && drawing instanceof HSSFPatriarch patriarch) {
            for (HSSFShape shape : patriarch.getChildren()) {
                if (!(shape instanceof HSSFSimpleShape simple)
                        || simple.getShapeType() != HSSFSimpleShape.OBJECT_TYPE_COMBO_BOX) {
                    return true;
                }
            }
            return false;
        }
        return drawing.iterator().hasNext();
    }

    private static List<String> detectUnsupportedFeatures(Path path, Workbook workbook) {
        Set<String> features = new LinkedHashSet<>();
        if (workbook instanceof XSSFWorkbook xwb) {
            if (!xwb.getExternalLinksTable().isEmpty()) features.add("外部链接");
            if (!xwb.getPivotTables().isEmpty()) features.add("数据透视表");
            inspectOoxmlParts(path, features);
        } else if (workbook instanceof HSSFWorkbook) {
            inspectOleParts(path, features);
        }
        for (Sheet sheet : workbook) {
            if (sheet.getProtect()) features.add("受保护工作表");
            var drawing = sheet.getDrawingPatriarch();
            if (drawing != null && hasUnsupportedDrawing(sheet, drawing)) features.add("图形/图表/图片");
            if (!sheet.getCellComments().isEmpty()) features.add("批注");
            if (!sheet.getDataValidations().isEmpty()) features.add("数据验证");
            if (sheet.getSheetConditionalFormatting().getNumConditionalFormattings() > 0) {
                features.add("条件格式");
            }
            if (!sheet.getHyperlinkList().isEmpty()) features.add("超链接");
            if (sheet instanceof XSSFSheet xs) {
                if (!xs.getTables().isEmpty()) features.add("表格对象");
                if (!xs.getPivotTables().isEmpty()) features.add("数据透视表");
            }
        }
        return new ArrayList<>(features);
    }

    private static void inspectOoxmlParts(Path path, Set<String> features) {
        try (ZipFile zip = new ZipFile(path.toFile())) {
            Enumeration<? extends ZipEntry> entries = zip.entries();
            while (entries.hasMoreElements()) {
                String name = entries.nextElement().getName();
                String lower = name.toLowerCase(Locale.ROOT);
                if (lower.startsWith("xl/vbaproject") || lower.startsWith("xl/vba/")) {
                    features.add("宏");
                } else if (lower.startsWith("xl/charts/") || lower.startsWith("xl/drawings/")
                        || lower.startsWith("xl/media/") || lower.startsWith("xl/embeddings/")
                        || lower.startsWith("xl/activex/")) {
                    features.add("图形/图表/图片");
                } else if (lower.startsWith("xl/externallinks/")) {
                    features.add("外部链接");
                } else if (lower.startsWith("xl/pivottables/") || lower.startsWith("xl/pivotcache/")) {
                    features.add("数据透视表");
                } else if (lower.startsWith("xl/comments") || lower.startsWith("xl/threadedcomments/")) {
                    features.add("批注");
                }
            }
        } catch (IOException ignored) {
            // POI already opened the workbook; a part scan failure is not fatal.
        }
    }

    private static void inspectOleParts(Path path, Set<String> features) {
        try (InputStream input = Files.newInputStream(path);
             POIFSFileSystem fs = new POIFSFileSystem(input)) {
            inspectDirectory(fs.getRoot(), features);
        } catch (IOException | RuntimeException ignored) {
            // POI already opened the workbook; a part scan failure is not fatal.
        }
    }

    private static void inspectDirectory(DirectoryNode root, Set<String> features) {
        for (Entry entry : root) {
            String name = entry.getName().toLowerCase(Locale.ROOT);
            if (name.contains("vba") || name.contains("_vba_project")) {
                features.add("宏");
            }
            if (entry instanceof DirectoryNode dir) {
                inspectDirectory(dir, features);
            }
        }
    }

    public Path source() { return source; }
    public synchronized Workbook workbook() { return workbook; }
    public synchronized int sheetCount() { return workbook.getNumberOfSheets(); }
    public synchronized String sheetName(int index) { return workbook.getSheetName(index); }
    public synchronized boolean isHidden(int index) {
        return workbook.isSheetHidden(index) || workbook.isSheetVeryHidden(index);
    }
    public synchronized List<String> readOnlyReasons() { return List.copyOf(readOnlyReasons); }

    public synchronized List<SheetInfo> sheets() {
        List<SheetInfo> result = new ArrayList<>();
        for (SheetMeta meta : sheets) {
            result.add(new SheetInfo(meta.index, meta.name, meta.hidden, meta.rows, meta.columns,
                    meta.frozenRows, meta.frozenColumns));
        }
        return Collections.unmodifiableList(result);
    }

    public synchronized List<MergedRange> mergedRanges(int sheetIndex) {
        return sheets.get(sheetIndex).merged;
    }

    public synchronized MergedRange mergedRangeAt(int sheetIndex, int row, int column) {
        return sheets.get(sheetIndex).byCell.get(cellKey(row, column));
    }

    public synchronized boolean isMergedAnchor(int sheetIndex, int row, int column) {
        return sheets.get(sheetIndex).byAnchor.containsKey(cellKey(row, column));
    }

    public synchronized boolean isCoveredByMerge(int sheetIndex, int row, int column) {
        MergedRange range = mergedRangeAt(sheetIndex, row, column);
        return range != null && !range.isAnchor(row, column);
    }

    public synchronized int columnWidthPx(int sheetIndex, int column) {
        Sheet sheet = workbook.getSheetAt(sheetIndex);
        if (sheet.isColumnHidden(column)) return 0;
        return Math.max(24, Math.round(sheet.getColumnWidthInPixels(column)));
    }

    public synchronized void setColumnWidthPx(int sheetIndex, int column, int widthPx) {
        Sheet sheet = workbook.getSheetAt(sheetIndex);
        float chars = Math.max(0f, (Math.max(0, widthPx) - 5f) / 7f);
        int units = Math.max(0, Math.min(255 * 256, Math.round(chars * 256f)));
        sheet.setColumnWidth(column, units);
    }

    public synchronized int rowHeightPx(int sheetIndex, int row) {
        Sheet sheet = workbook.getSheetAt(sheetIndex);
        Row excelRow = sheet.getRow(row);
        if (excelRow != null && excelRow.getZeroHeight()) return 0;
        float points = excelRow == null ? sheet.getDefaultRowHeightInPoints() : excelRow.getHeightInPoints();
        if (points <= 0) points = sheet.getDefaultRowHeightInPoints();
        return Math.max(16, Math.round(points * 96f / 72f));
    }

    public synchronized void setRowHeightPx(int sheetIndex, int row, int heightPx) {
        Sheet sheet = workbook.getSheetAt(sheetIndex);
        Row excelRow = sheet.getRow(row);
        if (excelRow == null) excelRow = sheet.createRow(row);
        float points = Math.max(6f, Math.min(409f, heightPx * 72f / 96f));
        excelRow.setHeightInPoints(points);
    }

    public synchronized CellValue readCell(int sheetIndex, int rowIndex, int columnIndex) {
        Sheet sheet = workbook.getSheetAt(sheetIndex);
        Row row = sheet.getRow(rowIndex);
        Cell cell = row == null ? null
                : row.getCell(columnIndex, Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);
        if (cell == null) return CellValue.empty();
        String format = cellStyleFormat(cell);
        CellType type = cell.getCellType();
        if (type == CellType.BLANK) {
            return CellValue.typed(CellValue.Kind.EMPTY, "", "", null, "", format);
        }
        if (type == CellType.FORMULA) {
            String formula = cell.getCellFormula();
            String display = formatFormulaDisplay(cell);
            return CellValue.formula(formula, display, formula, format);
        }
        return switch (type) {
            case STRING -> {
                String value = cell.getStringCellValue();
                yield CellValue.typed(CellValue.Kind.TEXT, value, value, null, value, format);
            }
            case NUMERIC -> numericValue(cell, format);
            case BOOLEAN -> {
                boolean value = cell.getBooleanCellValue();
                yield CellValue.typed(CellValue.Kind.BOOLEAN, value ? "TRUE" : "FALSE",
                        value ? "TRUE" : "FALSE", null, Boolean.toString(value), format);
            }
            case ERROR -> {
                byte code = cell.getErrorCellValue();
                String error = FormulaError.forInt(code).getString();
                yield CellValue.typed(CellValue.Kind.ERROR, error, error, null,
                        Byte.toString(code), format);
            }
            default -> CellValue.empty();
        };
    }

    private CellValue numericValue(Cell cell, String format) {
        double value = cell.getNumericCellValue();
        if (DateUtil.isCellDateFormatted(cell)) {
            LocalDateTime dateTime = DateUtil.getLocalDateTime(value, isDate1904());
            String display = formatCellDisplay(cell);
            String edit = formatDateForEdit(dateTime);
            return CellValue.typed(CellValue.Kind.DATE, display, edit, null,
                    Double.toString(value), format);
        }
        String raw = numberRaw(value);
        String display = formatCellDisplay(cell);
        return CellValue.typed(CellValue.Kind.NUMBER, display, raw, null, raw, format);
    }

    private boolean isDate1904() {
        return workbook instanceof Date1904Support support && support.isDate1904();
    }

    private static String numberRaw(double value) {
        if (value == 0d) return "0";
        String text = java.math.BigDecimal.valueOf(value).stripTrailingZeros().toPlainString();
        return text;
    }

    private static String formatDateForEdit(LocalDateTime value) {
        if (value == null) return "";
        boolean midnight = value.getHour() == 0 && value.getMinute() == 0
                && value.getSecond() == 0 && value.getNano() == 0;
        if (midnight) return value.toLocalDate().format(DateTimeFormatter.ISO_LOCAL_DATE);
        if (value.getSecond() == 0 && value.getNano() == 0) {
            return value.format(DateTimeFormatter.ofPattern("yyyy-MM-dd HH:mm"));
        }
        if (value.getNano() == 0) {
            return value.format(DateTimeFormatter.ofPattern("yyyy-MM-dd HH:mm:ss"));
        }
        return value.format(DateTimeFormatter.ofPattern("yyyy-MM-dd HH:mm:ss.SSS"));
    }

    private String cellStyleFormat(Cell cell) {
        try {
            CellStyle style = cell.getCellStyle();
            String value = style == null ? null : style.getDataFormatString();
            return value == null ? "" : value;
        } catch (RuntimeException ex) {
            return "";
        }
    }

    private String formatCellDisplay(Cell cell) {
        try {
            return formatter.formatCellValue(cell);
        } catch (RuntimeException ex) {
            return cell.toString();
        }
    }

    private String formatFormulaDisplay(Cell cell) {
        try {
            String evaluated = formatter.formatCellValue(cell, evaluator);
            if (evaluated != null) return evaluated;
        } catch (RuntimeException ignored) {
            // 不支持的函数仍可能带有 WPS 写入的有效结果。
        }
        String unavailable = "[无法计算，缺少缓存] =" + cell.getCellFormula();
        try {
            if (cell instanceof org.apache.poi.xssf.usermodel.XSSFCell xssf && xssf.getRawValue() == null) {
                return unavailable;
            }
            return formatter.formatCellValue(cell);
        } catch (RuntimeException ex) {
            return unavailable;
        }
    }

    public synchronized CellStyleData styleAt(int sheetIndex, int rowIndex, int columnIndex) {
        Sheet sheet = workbook.getSheetAt(sheetIndex);
        Row row = sheet.getRow(rowIndex);
        Cell cell = row == null ? null : row.getCell(columnIndex);
        CellStyle style = cell != null ? cell.getCellStyle() : null;
        if (style == null && row != null) style = row.getRowStyle();
        if (style == null) style = sheet.getColumnStyle(columnIndex);
        if (style == null) return CellStyleData.defaultStyle();

        Font font = workbook.getFontAt(style.getFontIndexAsInt());
        Color foreground = fontColor(font);
        Color background = background(style);
        boolean numeric = cell != null && cell.getCellType() == CellType.NUMERIC;
        int horizontal = horizontalAlignment(style.getAlignment(), numeric);
        int vertical = verticalAlignment(style.getVerticalAlignment());
        CellStyleData.Borders borders = borders(style);
        return new CellStyleData(
                font.getFontName(),
                font.getFontHeightInPoints(),
                font.getBold(),
                font.getItalic(),
                font.getUnderline() != 0,
                font.getStrikeout(),
                foreground == null ? Color.BLACK : foreground,
                background,
                horizontal,
                vertical,
                style.getWrapText(),
                borders,
                style.getDataFormatString() == null ? "" : style.getDataFormatString()
        );
    }

    public synchronized boolean allWrapText(int sheetIndex, int[] rows, int[] columns) {
        Sheet sheet = checkSheetAndCoordinates(sheetIndex, rows, columns);
        for (int rowIndex : rows) {
            Row row = sheet.getRow(rowIndex);
            for (int columnIndex : columns) {
                Cell cell = row == null ? null : row.getCell(columnIndex);
                if (!effectiveCellStyle(sheet, row, cell, columnIndex).getWrapText()) {
                    return false;
                }
            }
        }
        return rows.length > 0 && columns.length > 0;
    }

    public synchronized List<CellWrapState> changeWrapText(int sheetIndex, int[] rows, int[] columns,
                                                           boolean wrapText) {
        checkSheetAndCoordinates(sheetIndex, rows, columns);
        List<CellWrapState> desired = new ArrayList<>(rows.length * columns.length);
        for (int row : rows) {
            for (int column : columns) {
                desired.add(new CellWrapState(row, column, wrapText));
            }
        }
        return applyWrapTextStates(sheetIndex, desired);
    }

    /**
     * Applies wrapText to the supplied cells while preserving every other property of each cell's
     * effective style. Returns the previous wrapText states of cells that actually changed.
     */
    public synchronized List<CellWrapState> applyWrapTextStates(int sheetIndex, List<CellWrapState> desiredStates) {
        if (desiredStates == null) throw new IllegalArgumentException("自动换行状态不能为空");
        if (sheetIndex < 0 || sheetIndex >= workbook.getNumberOfSheets()) {
            throw new IllegalArgumentException("工作表索引超出范围: " + sheetIndex);
        }
        Sheet sheet = workbook.getSheetAt(sheetIndex);
        int maxRow = workbook.getSpreadsheetVersion().getMaxRows() - 1;
        int maxCol = workbook.getSpreadsheetVersion().getMaxColumns() - 1;
        LinkedHashMap<Long, CellWrapState> deduplicated = new LinkedHashMap<>();
        for (CellWrapState state : desiredStates) {
            if (state == null) throw new IllegalArgumentException("自动换行状态不能为空");
            if (state.row() < 0 || state.row() > maxRow || state.column() < 0 || state.column() > maxCol) {
                throw new IllegalArgumentException("自动换行单元格超出工作表范围: row="
                        + state.row() + ", column=" + state.column());
            }
            deduplicated.put(cellKey(state.row(), state.column()), state);
        }

        List<PendingWrap> pending = new ArrayList<>();
        IdentityHashMap<CellStyle, java.util.Set<Boolean>> neededVariants = new IdentityHashMap<>();
        for (CellWrapState state : deduplicated.values()) {
            Row row = sheet.getRow(state.row());
            Cell cell = row == null ? null : row.getCell(state.column());
            CellStyle base = effectiveCellStyle(sheet, row, cell, state.column());
            if (base.getWrapText() == state.wrapText()) {
                continue;
            }
            CellStyle origin = wrapStyleOrigins.getOrDefault(base, base);
            if (origin.getWrapText() != state.wrapText()) {
                IdentityHashMap<Boolean, CellStyle> variants = wrapStyleVariants.get(origin);
                if (variants == null || !variants.containsKey(state.wrapText())) {
                    neededVariants.computeIfAbsent(origin, ignored -> new LinkedHashSet<>())
                            .add(state.wrapText());
                }
            }
            pending.add(new PendingWrap(state.row(), state.column(), base, state.wrapText()));
        }
        if (pending.isEmpty()) {
            return List.of();
        }
        int newStyles = 0;
        for (java.util.Set<Boolean> variants : neededVariants.values()) {
            newStyles += variants.size();
        }
        if (workbook instanceof HSSFWorkbook && workbook.getNumCellStyles() + newStyles > 4000) {
            throw new IllegalStateException("XLS 样式数量已达上限，无法继续设置自动换行");
        }

        List<AppliedWrap> applied = new ArrayList<>();
        List<CellWrapState> previous = new ArrayList<>();
        SheetMeta meta = sheets.get(sheetIndex);
        int previousRows = meta.rows;
        int previousColumns = meta.columns;
        try {
            for (PendingWrap item : pending) {
                Row row = sheet.getRow(item.row());
                boolean rowExisted = row != null;
                if (row == null) row = sheet.createRow(item.row());
                Cell cell = row.getCell(item.column());
                boolean cellExisted = cell != null;
                CellStyle oldStyle = cellExisted ? cell.getCellStyle() : null;
                if (cell == null) cell = row.createCell(item.column());
                CellStyle target = wrapStyleVariant(item.baseStyle(), item.wrapText());
                cell.setCellStyle(target);
                applied.add(new AppliedWrap(item.row(), item.column(), rowExisted, cellExisted, oldStyle));
                previous.add(new CellWrapState(item.row(), item.column(), !item.wrapText()));
                meta.rows = Math.max(meta.rows, item.row() + 1);
                meta.columns = Math.max(meta.columns, item.column() + 1);
            }
        } catch (RuntimeException ex) {
            for (int i = applied.size() - 1; i >= 0; i--) {
                AppliedWrap item = applied.get(i);
                Row row = sheet.getRow(item.row());
                if (!item.rowExisted()) {
                    if (row != null) sheet.removeRow(row);
                } else if (!item.cellExisted()) {
                    if (row != null) {
                        Cell cell = row.getCell(item.column());
                        if (cell != null) row.removeCell(cell);
                    }
                } else if (row != null && item.oldStyle() != null) {
                    Cell cell = row.getCell(item.column());
                    if (cell != null) cell.setCellStyle(item.oldStyle());
                }
            }
            meta.rows = previousRows;
            meta.columns = previousColumns;
            throw new IllegalStateException("设置自动换行失败，已恢复原样式", ex);
        }
        return List.copyOf(previous);
    }

    private Sheet checkSheetAndCoordinates(int sheetIndex, int[] rows, int[] columns) {
        if (rows == null || columns == null || rows.length == 0 || columns.length == 0) {
            throw new IllegalArgumentException("自动换行选区不能为空");
        }
        if (sheetIndex < 0 || sheetIndex >= workbook.getNumberOfSheets()) {
            throw new IllegalArgumentException("工作表索引超出范围: " + sheetIndex);
        }
        int maxRow = workbook.getSpreadsheetVersion().getMaxRows() - 1;
        int maxCol = workbook.getSpreadsheetVersion().getMaxColumns() - 1;
        for (int row : rows) {
            if (row < 0 || row > maxRow) throw new IllegalArgumentException("行索引超出范围: " + row);
        }
        for (int column : columns) {
            if (column < 0 || column > maxCol) throw new IllegalArgumentException("列索引超出范围: " + column);
        }
        return workbook.getSheetAt(sheetIndex);
    }

    private CellStyle effectiveCellStyle(Sheet sheet, Row row, Cell cell, int column) {
        if (cell != null) return cell.getCellStyle();
        CellStyle style = row == null ? null : row.getRowStyle();
        if (style == null) style = sheet.getColumnStyle(column);
        if (style == null) style = workbook.getCellStyleAt(0);
        return style;
    }

    private CellStyle wrapStyleVariant(CellStyle base, boolean wrapText) {
        if (base.getWrapText() == wrapText) return base;
        CellStyle origin = wrapStyleOrigins.getOrDefault(base, base);
        if (origin.getWrapText() == wrapText) return origin;
        IdentityHashMap<Boolean, CellStyle> variants = wrapStyleVariants.computeIfAbsent(
                origin, ignored -> new IdentityHashMap<>());
        CellStyle existing = variants.get(wrapText);
        if (existing != null) return existing;
        CellStyle clone = workbook.createCellStyle();
        clone.cloneStyleFrom(origin);
        clone.setWrapText(wrapText);
        variants.put(wrapText, clone);
        wrapStyleOrigins.put(clone, origin);
        return clone;
    }

    private record PendingWrap(int row, int column, CellStyle baseStyle, boolean wrapText) { }

    private record AppliedWrap(int row, int column, boolean rowExisted, boolean cellExisted,
                               CellStyle oldStyle) { }

    private Color fontColor(Font font) {
        if (font instanceof XSSFFont xf) return toAwt(xf.getXSSFColor());
        if (font instanceof HSSFFont && workbook instanceof HSSFWorkbook hwb) {
            return toAwt(hwb.getCustomPalette().getColor(font.getColor()));
        }
        return null;
    }

    private Color background(CellStyle style) {
        if (style.getFillPattern() == FillPatternType.NO_FILL) return null;
        Color color = toAwt(style.getFillForegroundColorColor());
        if (color == null && workbook instanceof HSSFWorkbook hwb) {
            color = toAwt(hwb.getCustomPalette().getColor(style.getFillForegroundColor()));
        }
        return color;
    }

    private static Color toAwt(org.apache.poi.ss.usermodel.Color color) {
        if (color == null) return null;
        if (color instanceof XSSFColor xssf) {
            byte[] rgb = xssf.getRGB();
            if (rgb != null && rgb.length >= 3) {
                return new Color(rgb[0] & 0xff, rgb[1] & 0xff, rgb[2] & 0xff);
            }
            byte[] argb = xssf.getARGB();
            if (argb != null && argb.length >= 4) {
                return new Color(argb[1] & 0xff, argb[2] & 0xff, argb[3] & 0xff);
            }
        } else if (color instanceof HSSFColor hssf) {
            short[] triplet = hssf.getTriplet();
            if (triplet != null && triplet.length >= 3) {
                return new Color(triplet[0] & 0xff, triplet[1] & 0xff, triplet[2] & 0xff);
            }
        }
        return null;
    }

    private static int horizontalAlignment(HorizontalAlignment alignment, boolean numeric) {
        if (alignment == null) return numeric ? SwingConstants.RIGHT : SwingConstants.LEADING;
        return switch (alignment) {
            case CENTER, CENTER_SELECTION -> SwingConstants.CENTER;
            case RIGHT -> SwingConstants.RIGHT;
            case GENERAL -> numeric ? SwingConstants.RIGHT : SwingConstants.LEADING;
            case LEFT, FILL, DISTRIBUTED, JUSTIFY -> SwingConstants.LEADING;
            default -> numeric ? SwingConstants.RIGHT : SwingConstants.LEADING;
        };
    }

    private static int verticalAlignment(VerticalAlignment alignment) {
        if (alignment == null) return SwingConstants.CENTER;
        return switch (alignment) {
            case TOP -> SwingConstants.TOP;
            case BOTTOM -> SwingConstants.BOTTOM;
            default -> SwingConstants.CENTER;
        };
    }

    private static CellStyleData.Borders borders(CellStyle style) {
        return new CellStyleData.Borders(
                border(style.getBorderTop()),
                border(style.getBorderLeft()),
                border(style.getBorderBottom()),
                border(style.getBorderRight())
        );
    }

    private static CellStyleData.BorderSide border(BorderStyle borderStyle) {
        if (borderStyle == null || borderStyle == BorderStyle.NONE) {
            return CellStyleData.BorderSide.none();
        }
        int width = borderStyle == BorderStyle.THIN ? 1
                : (borderStyle == BorderStyle.MEDIUM || borderStyle == BorderStyle.THICK
                || borderStyle == BorderStyle.DOUBLE) ? 2 : 1;
        return new CellStyleData.BorderSide(width, new Color(140, 140, 140));
    }

    public synchronized void apply(int sheetIndex, int rowIndex, int columnIndex, String value) {
        Sheet sheet = workbook.getSheetAt(sheetIndex);
        CellValue previous = readCell(sheetIndex, rowIndex, columnIndex);
        Row row = sheet.getRow(rowIndex);
        if (row == null) row = sheet.createRow(rowIndex);
        Cell cell = row.getCell(columnIndex, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK);
        try {
            CellEditApplier.apply(cell, value);
        } catch (RuntimeException ex) {
            try {
                applySnapshot(sheetIndex, rowIndex, columnIndex, previous);
            } catch (RuntimeException ignored) {
                // Preserve the original edit error below.
            }
            throw ex;
        }
        noteWrittenCell(sheetIndex, rowIndex, columnIndex);
    }

    public synchronized void applySnapshot(int sheetIndex, int rowIndex, int columnIndex, CellValue snapshot) {
        Sheet sheet = workbook.getSheetAt(sheetIndex);
        Row row = sheet.getRow(rowIndex);
        if (row == null) row = sheet.createRow(rowIndex);
        Cell cell = row.getCell(columnIndex, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK);
        // POI can leave a stale <is> entry when overwriting an inlineStr cell directly.
        cell.setBlank();
        switch (snapshot.kind()) {
            case EMPTY -> { }
            case TEXT -> cell.setCellValue(snapshot.rawValue());
            case NUMBER, DATE -> cell.setCellValue(Double.parseDouble(snapshot.rawValue()));
            case BOOLEAN -> cell.setCellValue(Boolean.parseBoolean(snapshot.rawValue()));
            case FORMULA -> cell.setCellFormula(snapshot.formula());
            case ERROR -> cell.setCellErrorValue(Byte.parseByte(snapshot.rawValue()));
        }
        noteWrittenCell(sheetIndex, rowIndex, columnIndex);
    }

    synchronized boolean changedOnDisk() throws IOException {
        return !baseline.equals(FileFingerprint.capture(source));
    }

    private static byte[] snapshot(Workbook book) throws IOException {
        ByteArrayOutputStream output = new ByteArrayOutputStream();
        book.write(output);
        return output.toByteArray();
    }

    // 结构操作可能修改其他工作表中的引用。只在副本上迁移，重读成功后才替换当前工作簿。
    synchronized EditHistory.Change changeStructure(int sheet, boolean rows, int index, int count,
                                                     boolean insert) throws IOException {
        if (closed || !readOnlyReasons.isEmpty() || !Files.isWritable(source)) {
            throw new IOException("工作簿不可编辑，无法调整行列");
        }
        byte[] before = snapshot(workbook);
        byte[] after;
        try (Workbook copy = WorkbookFactory.create(new ByteArrayInputStream(before))) {
            SheetStructure.change(copy, sheet, rows, index, count, insert);
            copy.setForceFormulaRecalculation(true);
            after = snapshot(copy);
        }
        restoreSnapshot(after);
        return new EditHistory.Change() {
            @Override public void undo() { restoreSnapshot(before); }
            @Override public void redo() { restoreSnapshot(after); }
        };
    }

    synchronized EditHistory.Change createSheet() throws IOException {
        ensureSheetOperationAllowed("新建工作表");
        if (workbook instanceof HSSFWorkbook && workbook.getNumberOfSheets() >= 255) {
            throw new IOException("XLS 工作簿最多支持 255 个工作表");
        }
        byte[] before = snapshot(workbook);
        byte[] after;
        try (Workbook copy = WorkbookFactory.create(new ByteArrayInputStream(before))) {
            copy.createSheet(nextSheetName(copy));
            after = snapshot(copy);
        }
        restoreSnapshot(after);
        return snapshotChange(before, after);
    }

    synchronized EditHistory.Change deleteSheet(int sheetIndex) throws IOException {
        ensureSheetOperationAllowed("删除工作表");
        if (sheetIndex < 0 || sheetIndex >= workbook.getNumberOfSheets()) {
            throw new IllegalArgumentException("工作表索引超出范围: " + sheetIndex);
        }
        if (workbook.getNumberOfSheets() <= 1) {
            throw new IOException("不能删除最后一个工作表");
        }
        boolean targetHidden = workbook.isSheetHidden(sheetIndex) || workbook.isSheetVeryHidden(sheetIndex);
        int visibleCount = 0;
        for (int i = 0; i < workbook.getNumberOfSheets(); i++) {
            if (!workbook.isSheetHidden(i) && !workbook.isSheetVeryHidden(i)) visibleCount++;
        }
        if (!targetHidden && visibleCount <= 1) {
            throw new IOException("至少需要保留一个可见工作表");
        }
        String targetName = workbook.getSheetName(sheetIndex);
        validateSheetReferences(workbook, sheetIndex, targetName);
        byte[] before = snapshot(workbook);
        byte[] after;
        try (Workbook copy = WorkbookFactory.create(new ByteArrayInputStream(before))) {
            for (Name name : new ArrayList<>(copy.getAllNames())) {
                if (name.getSheetIndex() == sheetIndex) copy.removeName(name);
            }
            copy.removeSheetAt(sheetIndex);
            after = snapshot(copy);
        }
        restoreSnapshot(after);
        return snapshotChange(before, after);
    }

    private void ensureSheetOperationAllowed(String action) throws IOException {
        if (closed) throw new IOException("工作簿已关闭");
        if (!readOnlyReasons.isEmpty() || !Files.isWritable(source)) {
            throw new IOException("工作簿不可编辑，无法" + action);
        }
    }

    private EditHistory.Change snapshotChange(byte[] before, byte[] after) {
        return new EditHistory.Change() {
            @Override public void undo() { restoreSnapshot(before); }
            @Override public void redo() { restoreSnapshot(after); }
        };
    }

    private static String nextSheetName(Workbook target) {
        Set<String> existing = new HashSet<>();
        for (int i = 0; i < target.getNumberOfSheets(); i++) {
            existing.add(target.getSheetName(i).toLowerCase(Locale.ROOT));
        }
        for (int i = 1; i < Integer.MAX_VALUE; i++) {
            String candidate = "Sheet" + i;
            if (!existing.contains(candidate.toLowerCase(Locale.ROOT))) return candidate;
        }
        throw new IllegalStateException("无法生成唯一的工作表名称");
    }

    private static void validateSheetReferences(Workbook target, int targetIndex, String targetName) throws IOException {
        FormulaParsingWorkbook parsingWorkbook = target instanceof XSSFWorkbook xwb
                ? org.apache.poi.xssf.usermodel.XSSFEvaluationWorkbook.create(xwb)
                : org.apache.poi.hssf.usermodel.HSSFEvaluationWorkbook.create((HSSFWorkbook) target);
        for (int i = 0; i < target.getNumberOfSheets(); i++) {
            if (i == targetIndex) continue;
            Sheet sheet = target.getSheetAt(i);
            for (Row row : sheet) {
                for (Cell cell : row) {
                    if (cell.getCellType() != CellType.FORMULA) continue;
                    String formula = cell.getCellFormula();
                    if (formula == null || formula.trim().isEmpty()) continue;
                    if (referencesSheet(target, parsingWorkbook, i, row.getRowNum(), formula,
                            FormulaType.CELL, targetIndex, targetName)) {
                        throw new IOException("工作表“" + sheet.getSheetName()
                                + "”的公式引用了待删除工作表“" + targetName + "”，暂不支持安全删除");
                    }
                }
            }
        }
        for (Name name : target.getAllNames()) {
            if (name.getSheetIndex() == targetIndex) continue;
            String formula;
            try {
                formula = name.getRefersToFormula();
            } catch (RuntimeException ex) {
                throw new IOException("定义名称“" + name.getNameName() + "”无法解析，暂不支持安全删除工作表", ex);
            }
            if (formula == null || formula.trim().isEmpty()) continue;
            int scope = Math.max(0, name.getSheetIndex());
            if (referencesSheet(target, parsingWorkbook, scope, -1, formula,
                    FormulaType.NAMEDRANGE, targetIndex, targetName)) {
                throw new IOException("定义名称“" + name.getNameName() + "”引用了待删除工作表“"
                        + targetName + "”，暂不支持安全删除");
            }
        }
    }

    private static boolean referencesSheet(Workbook target, FormulaParsingWorkbook parsingWorkbook,
                                           int scopeSheet, int row, String formula, FormulaType type,
                                           int targetIndex, String targetName) throws IOException {
        Ptg[] tokens;
        try {
            tokens = FormulaParser.parse(formula, parsingWorkbook, type, scopeSheet, row);
        } catch (RuntimeException ex) {
            throw new IOException("公式“" + formula + "”无法解析，暂不支持安全删除工作表", ex);
        }
        for (Ptg token : tokens) {
            if (token instanceof Ref3DPxg ref) {
                if (ref.getExternalWorkbookNumber() > 0) continue;
                if (rangeContainsSheet(target, ref.getSheetName(), ref.getLastSheetName(), targetIndex, targetName)) {
                    return true;
                }
            } else if (token instanceof Area3DPxg area) {
                if (area.getExternalWorkbookNumber() > 0) continue;
                if (rangeContainsSheet(target, area.getSheetName(), area.getLastSheetName(), targetIndex, targetName)) {
                    return true;
                }
            } else if (token instanceof Ref3DPtg ref) {
                if (externalSheetMatches(target, parsingWorkbook, ref.getExternSheetIndex(), targetIndex, targetName)) {
                    return true;
                }
            } else if (token instanceof Area3DPtg area) {
                if (externalSheetMatches(target, parsingWorkbook, area.getExternSheetIndex(), targetIndex, targetName)) {
                    return true;
                }
            }
        }
        return false;
    }

    private static boolean rangeContainsSheet(Workbook target, String first, String last,
                                              int targetIndex, String targetName) {
        if (first == null || first.isBlank()) return false;
        if (first.indexOf(':') >= 0) {
            String[] parts = first.split(":", 2);
            first = parts[0].replace("'", "");
            last = parts[1].replace("'", "");
        }
        int firstIndex = sheetIndexIgnoreCase(target, first);
        if (last == null || last.isBlank()) return first.equalsIgnoreCase(targetName) || firstIndex == targetIndex;
        int lastIndex = sheetIndexIgnoreCase(target, last);
        if (firstIndex < 0 || lastIndex < 0) return first.equalsIgnoreCase(targetName) || last.equalsIgnoreCase(targetName);
        int low = Math.min(firstIndex, lastIndex);
        int high = Math.max(firstIndex, lastIndex);
        return targetIndex >= low && targetIndex <= high;
    }

    private static boolean externalSheetMatches(Workbook target, FormulaParsingWorkbook parsingWorkbook,
                                                int externSheetIndex, int targetIndex, String targetName) {
        try {
            var external = ((org.apache.poi.ss.formula.FormulaRenderingWorkbook) parsingWorkbook)
                    .getExternalSheet(externSheetIndex);
            if (external != null && rangeContainsSheet(target, external.getSheetName(), null,
                    targetIndex, targetName)) return true;
            int targetExtern = parsingWorkbook.getExternalSheetIndex(targetName);
            return externSheetIndex == targetExtern;
        } catch (RuntimeException ignored) {
            return true;
        }
    }

    private static int sheetIndexIgnoreCase(Workbook target, String name) {
        for (int i = 0; i < target.getNumberOfSheets(); i++) {
            if (target.getSheetName(i).equalsIgnoreCase(name)) return i;
        }
        return -1;
    }

    private synchronized void restoreSnapshot(byte[] bytes) {
        if (closed) throw new IllegalStateException("工作簿已关闭");
        try {
            WorkbookService next = new WorkbookService(source, WorkbookFactory.create(new ByteArrayInputStream(bytes)));
            try {
                next.rebuildMetadata();
            } catch (RuntimeException ex) {
                next.close();
                throw ex;
            }
            replaceWorkbook(next);
        } catch (IOException ex) {
            throw new IllegalStateException("无法恢复工作簿结构", ex);
        }
    }

    private void replaceWorkbook(WorkbookService next) {
        Workbook old = workbook;
        workbook = next.workbook;
        evaluator = next.evaluator;
        sheets.clear();
        sheets.addAll(next.sheets);
        wrapStyleVariants.clear();
        wrapStyleOrigins.clear();
        try { old.close(); } catch (IOException ignored) { }
    }

    public synchronized void save() throws IOException {
        if (closed) throw new IOException("工作簿已关闭");
        if (!readOnlyReasons.isEmpty()) {
            throw new IOException("当前工作簿包含暂不支持安全保存的特性: "
                    + String.join("、", readOnlyReasons));
        }
        FileFingerprint current;
        try {
            current = FileFingerprint.capture(source);
        } catch (IOException ex) {
            throw new ExternalModificationException("源文件已不存在或无法读取，未覆盖源文件", ex);
        }
        if (!current.equals(baseline)) {
            throw new ExternalModificationException("文件已被其他程序修改，未覆盖源文件。请重新加载后再保存。");
        }
        Path parent = source.toAbsolutePath().getParent();
        Path temporary = Files.createTempFile(parent, ".xls-editor-", ".tmp");
        try {
            // 保存时也更新屏幕外的公式缓存，避免其他读取器继续显示编辑前的结果。
            boolean needsRecalculation = false;
            for (Sheet sheet : workbook) {
                for (Row row : sheet) {
                    for (Cell cell : row) {
                        if (cell.getCellType() != CellType.FORMULA) continue;
                        try {
                            evaluator.evaluateFormulaCell(cell);
                        } catch (RuntimeException unsupported) {
                            needsRecalculation = true;
                        }
                    }
                }
            }
            if (needsRecalculation) workbook.setForceFormulaRecalculation(true);
            try (OutputStream output = Files.newOutputStream(temporary)) {
                workbook.write(output);
            }
            validateWorkbook(temporary);
            if (changedOnDisk()) throw new ExternalModificationException("写入期间源文件已改变，未覆盖外部修改");
            try {
                Files.move(temporary, source, StandardCopyOption.REPLACE_EXISTING,
                        StandardCopyOption.ATOMIC_MOVE);
            } catch (java.nio.file.AtomicMoveNotSupportedException ignored) {
                Files.move(temporary, source, StandardCopyOption.REPLACE_EXISTING);
            }
            baseline = FileFingerprint.capture(source);
        } finally {
            try { Files.deleteIfExists(temporary); } catch (IOException ignored) { }
        }
    }

    private void validateWorkbook(Path temporary) throws IOException {
        try (InputStream input = Files.newInputStream(temporary);
             Workbook check = WorkbookFactory.create(input)) {
            if (check.getNumberOfSheets() != workbook.getNumberOfSheets()) {
                throw new IOException("临时工作簿校验失败: sheet 数量不一致");
            }
        } catch (org.apache.poi.EncryptedDocumentException ex) {
            throw new IOException("临时工作簿校验失败: 无法读取", ex);
        } catch (RuntimeException ex) {
            throw new IOException("临时工作簿校验失败: " + ex.getMessage(), ex);
        }
    }

    public synchronized void reload() throws IOException {
        if (closed) throw new IOException("工作簿已关闭");
        WorkbookService next = open(source);
        replaceWorkbook(next);
        readOnlyReasons.clear();
        readOnlyReasons.addAll(next.readOnlyReasons);
        baseline = next.baseline;
    }

    @Override public synchronized void close() throws IOException {
        if (closed) return;
        closed = true;
        workbook.close();
    }

    private record FileFingerprint(long size, long modifiedMillis, String sha256) {
        static FileFingerprint capture(Path path) throws IOException {
            long size = Files.size(path);
            long modified = Files.getLastModifiedTime(path).toMillis();
            MessageDigest digest;
            try {
                digest = MessageDigest.getInstance("SHA-256");
            } catch (NoSuchAlgorithmException ex) {
                throw new IOException("SHA-256 不可用", ex);
            }
            try (InputStream input = Files.newInputStream(path)) {
                byte[] buffer = new byte[8192];
                int read;
                while ((read = input.read(buffer)) >= 0) {
                    if (read > 0) digest.update(buffer, 0, read);
                }
            }
            StringBuilder hex = new StringBuilder();
            for (byte b : digest.digest()) hex.append(String.format("%02x", b & 0xff));
            return new FileFingerprint(size, modified, hex.toString());
        }
    }
}
