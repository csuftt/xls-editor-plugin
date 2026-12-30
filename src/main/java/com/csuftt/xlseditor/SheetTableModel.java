package com.csuftt.xlseditor;

import javax.swing.table.AbstractTableModel;
import java.util.function.Consumer;

/** Table model backed by a WorkbookService, including merge and style metadata. */
public final class SheetTableModel extends AbstractTableModel {
    public interface CellCommitter {
        boolean commit(SheetTableModel model, int row, int column, String input);
    }

    /** Minimum editable range offered for even a tiny/empty worksheet. */
    public static final int INITIAL_MIN_ROWS = 100;
    public static final int INITIAL_MIN_COLUMNS = 26;
    /** Extra reserved rows/columns after the worksheet's actually used extent. */
    public static final int INITIAL_RESERVED_ROWS = 50;
    public static final int INITIAL_RESERVED_COLUMNS = 10;
    /** Growth chunks used when the viewport or selection approaches the reserved edge. */
    public static final int ROW_GROWTH_STEP = 50;
    public static final int COLUMN_GROWTH_STEP = 10;

    private final WorkbookService service;
    private final int sheetIndex;
    /** Reserved editable range exposed to the table; never materialized in the workbook. */
    private int rowCount;
    private int columnCount;
    private final int maxRowLimit;
    private final int maxColumnLimit;
    private final boolean readOnly;
    private CellCommitter committer;
    private final Consumer<SheetTableModel> changed;
    private boolean editable = true;

    public SheetTableModel(WorkbookService service, WorkbookService.SheetInfo info,
                           boolean readOnly, Consumer<SheetTableModel> changed) {
        this.service = service;
        this.sheetIndex = info.index();
        this.maxRowLimit = Math.max(1, service.maxRows());
        this.maxColumnLimit = Math.max(1, service.maxColumns());
        int usedRows = Math.max(1, Math.min(maxRowLimit, service.usedRows(sheetIndex)));
        int usedColumns = Math.max(1, Math.min(maxColumnLimit, service.usedColumns(sheetIndex)));
        this.rowCount = initialRange(usedRows, INITIAL_MIN_ROWS, INITIAL_RESERVED_ROWS, maxRowLimit);
        this.columnCount = initialRange(usedColumns, INITIAL_MIN_COLUMNS,
                INITIAL_RESERVED_COLUMNS, maxColumnLimit);
        this.readOnly = readOnly;
        this.changed = changed;
    }

    private static int initialRange(int used, int minimum, int reserve, int limit) {
        long preferred = Math.max(minimum, (long) used + reserve);
        return (int) Math.max(1, Math.min(limit, preferred));
    }

    public void setCommitter(CellCommitter committer) { this.committer = committer; }
    public void setEditable(boolean editable) { this.editable = editable; }
    public int sheetIndex() { return sheetIndex; }

    /** Actual used extent as reported by the workbook service (1-based minimum). */
    public int usedRows() {
        return Math.max(1, Math.min(maxRowLimit, service.usedRows(sheetIndex)));
    }

    public int usedColumns() {
        return Math.max(1, Math.min(maxColumnLimit, service.usedColumns(sheetIndex)));
    }

    public int maxRows() { return maxRowLimit; }
    public int maxColumns() { return maxColumnLimit; }

    @Override public int getRowCount() { return rowCount; }
    @Override public int getColumnCount() { return columnCount; }
    @Override public String getColumnName(int column) { return columnName(column); }
    @Override public Class<?> getColumnClass(int columnIndex) { return CellValue.class; }

    /**
     * Grows the reserved row range so that at least {@code minimumRowCount} rows are
     * available. Only the table model's range changes; no blank workbook cells are created.
     */
    public boolean ensureRowCount(int minimumRowCount) {
        if (minimumRowCount <= rowCount) return false;
        int requested = Math.min(maxRowLimit, minimumRowCount);
        long grown = Math.max((long) requested, (long) rowCount + ROW_GROWTH_STEP);
        int target = (int) Math.min(maxRowLimit, grown);
        if (target <= rowCount) return false;
        int old = rowCount;
        rowCount = target;
        fireTableRowsInserted(old, rowCount - 1);
        return true;
    }

    /**
     * Grows the reserved column range. The owning table synchronizes its column model
     * after this call so existing column widths and selection are retained.
     */
    public boolean ensureColumnCount(int minimumColumnCount) {
        if (minimumColumnCount <= columnCount) return false;
        int requested = Math.min(maxColumnLimit, minimumColumnCount);
        long grown = Math.max((long) requested, (long) columnCount + COLUMN_GROWTH_STEP);
        int target = (int) Math.min(maxColumnLimit, grown);
        if (target <= columnCount) return false;
        columnCount = target;
        return true;
    }

    public CellValue cell(int row, int column) {
        return service.readCell(sheetIndex, row, column);
    }

    @Override public Object getValueAt(int row, int column) {
        return cell(row, column);
    }

    @Override public boolean isCellEditable(int row, int column) {
        return editable && !readOnly && !service.isCoveredByMerge(sheetIndex, row, column);
    }

    @Override public void setValueAt(Object value, int row, int column) {
        if (!isCellEditable(row, column)) return;
        String input = value == null ? "" : value.toString();
        boolean applied;
        if (committer != null) {
            applied = committer.commit(this, row, column, input);
        } else {
            CellValue old = service.readCell(sheetIndex, row, column);
            if (old.editText().equals(input)) {
                applied = false;
            } else {
                try {
                    service.apply(sheetIndex, row, column, input);
                    applied = true;
                } catch (RuntimeException ex) {
                    applied = false;
                }
            }
        }
        if (applied) {
            fireTableCellUpdated(row, column);
            if (changed != null) changed.accept(this);
        }
    }

    public void refreshCell(int row, int column) {
        fireTableCellUpdated(row, column);
    }

    public void refreshAll() {
        if (rowCount > 0) fireTableRowsUpdated(0, rowCount - 1);
    }

    public WorkbookService.MergedRange mergedRangeAt(int row, int column) {
        return service.mergedRangeAt(sheetIndex, row, column);
    }

    public java.util.List<WorkbookService.MergedRange> mergedRanges() {
        return service.mergedRanges(sheetIndex);
    }

    public CellStyleData styleAt(int row, int column) {
        return service.styleAt(sheetIndex, row, column);
    }

    public int columnWidthPx(int column) {
        return service.columnWidthPx(sheetIndex, column);
    }

    public int rowHeightPx(int row) {
        return service.rowHeightPx(sheetIndex, row);
    }

    public static String columnName(int index) {
        StringBuilder result = new StringBuilder();
        int value = index + 1;
        while (value > 0) {
            int remainder = (value - 1) % 26;
            result.append((char) ('A' + remainder));
            value = (value - 1) / 26;
        }
        return result.reverse().toString();
    }
}
