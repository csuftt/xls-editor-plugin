package com.csuftt.xlseditor;

import javax.swing.BorderFactory;
import javax.swing.DefaultCellEditor;
import javax.swing.DefaultListSelectionModel;
import javax.swing.JTable;
import javax.swing.JTextField;
import javax.swing.JViewport;
import javax.swing.SwingConstants;
import javax.swing.SwingUtilities;
import javax.swing.border.EmptyBorder;
import javax.swing.border.LineBorder;
import javax.swing.event.ChangeEvent;
import javax.swing.event.ChangeListener;
import javax.swing.event.ListSelectionEvent;
import javax.swing.event.ListSelectionListener;
import javax.swing.event.TableColumnModelEvent;
import javax.swing.event.TableColumnModelListener;
import javax.swing.table.JTableHeader;
import javax.swing.table.TableColumn;
import java.awt.Color;
import java.awt.Container;
import java.awt.Dimension;
import java.awt.FontMetrics;
import java.awt.Graphics;
import java.awt.Graphics2D;
import java.awt.Point;
import java.awt.Rectangle;
import java.awt.event.MouseAdapter;
import java.awt.event.MouseEvent;
import java.util.Arrays;
import java.util.Objects;

/** JTable with Excel merged-cell geometry, fixed initial layout and cell rendering. */
public final class MergedCellTable extends JTable {
    /** 整行/整列选区状态；anchor 固定，lead 随 Shift 点击变化。 */
    record AxisSelection(boolean rows, int anchor, int lead) {
        int first() { return Math.min(anchor, lead); }
        int last() { return Math.max(anchor, lead); }
        int count() { return last() - first() + 1; }
    }

    private static final int EDGE_MARGIN_ROWS = 10;
    private static final int EDGE_MARGIN_COLUMNS = 3;
    private static final int OVERFLOW_LOOKBACK_COLUMNS = 32;
    private static final int HEADER_RESIZE_ZONE = 6;
    private static final Color AXIS_SELECTION_TINT = new Color(0x5C, 0x7E, 0x6B, 34);

    private int[] rowOffsets;
    private int[] columnOffsets;
    private boolean expanding;
    private AxisSelection axisSelection;
    private JViewport viewport;
    private final ChangeListener viewportListener = event -> {
        JViewport current = viewport;
        if (current != null) ensureVisibleBounds(current.getViewRect());
    };
    private final ListSelectionListener selectionListener = event -> {
        if (!event.getValueIsAdjusting()) ensureSelectionNearEdge();
    };

    public MergedCellTable(SheetTableModel model) {
        super(model);
        setAutoCreateColumnsFromModel(false);
        setAutoResizeMode(AUTO_RESIZE_OFF);
        setCellSelectionEnabled(true);
        setFillsViewportHeight(false);
        setShowGrid(false);
        setIntercellSpacing(new Dimension(0, 0));
        setRowMargin(0);
        setSurrendersFocusOnKeystroke(true);
        setFont(XlsTheme.UI_FONT);
        setBackground(XlsTheme.SURFACE);
        setForeground(XlsTheme.TEXT);
        setSelectionBackground(XlsTheme.ACCENT_SOFT);
        setSelectionForeground(XlsTheme.TEXT);
        setGridColor(XlsTheme.GRID);
        setDefaultRenderer(CellValue.class, new ExcelCellRenderer());
        JTextField editorField = new JTextField();
        editorField.setFont(XlsTheme.UI_FONT);
        editorField.setForeground(XlsTheme.TEXT);
        editorField.setBackground(XlsTheme.SURFACE);
        editorField.setCaretColor(XlsTheme.TEXT);
        editorField.setBorder(BorderFactory.createCompoundBorder(
                new LineBorder(XlsTheme.ACCENT, 2),
                new EmptyBorder(0, 3, 0, 3)));
        DefaultCellEditor editor = new DefaultCellEditor(editorField);
        editor.setClickCountToStart(2);
        setDefaultEditor(CellValue.class, editor);
        JTableHeader header = getTableHeader();
        header.setReorderingAllowed(false);
        header.setFont(XlsTheme.UI_FONT);
        header.setForeground(XlsTheme.TEXT);
        header.setBackground(XlsTheme.HEADER_BACKGROUND);
        header.setDefaultRenderer(new ExcelHeaderRenderer());
        header.setPreferredSize(new Dimension(0, 27));
        installHeaderSelection(header);
        getColumnModel().addColumnModelListener(new TableColumnModelListener() {
            @Override public void columnAdded(TableColumnModelEvent e) { invalidateColumnOffsets(); }
            @Override public void columnRemoved(TableColumnModelEvent e) { invalidateColumnOffsets(); }
            @Override public void columnMoved(TableColumnModelEvent e) { invalidateColumnOffsets(); }
            @Override public void columnMarginChanged(ChangeEvent e) { invalidateColumnOffsets(); }
            @Override public void columnSelectionChanged(ListSelectionEvent e) { }
        });
        getSelectionModel().addListSelectionListener(selectionListener);
        getColumnModel().getSelectionModel().addListSelectionListener(selectionListener);
        addHierarchyListener(event -> installViewportListener());
        applyInitialLayout();
    }

    public SheetTableModel sheetModel() {
        return (SheetTableModel) getModel();
    }

    public void applyInitialLayout() {
        SheetTableModel model = sheetModel();
        syncColumnsFromModel();
        for (int column = 0; column < getColumnCount(); column++) {
            configureColumn(getColumnModel().getColumn(column), column, model);
        }
        setRowHeight(20);
        for (int row = 0; row < getRowCount(); row++) {
            setRowHeight(row, Math.max(1, model.rowHeightPx(row)));
        }
        invalidateRowOffsets();
        invalidateColumnOffsets();
    }

    private void configureColumn(TableColumn tableColumn, int column, SheetTableModel model) {
        int widthPx = model.columnWidthPx(column);
        tableColumn.setMinWidth(0);
        tableColumn.setPreferredWidth(Math.max(1, widthPx));
        tableColumn.setWidth(Math.max(0, widthPx));
    }

    /**
     * Ensures that the zero-based cell is within the editable model/column range.
     * Expands the reserved range when needed but never scrolls or selects the cell.
     *
     * @return true when the cell is addressable after the call, false when it is
     *         negative or beyond the workbook format limits.
     */
    public boolean ensureVisibleCell(int row, int column) {
        if (row < 0 || column < 0) return false;
        SheetTableModel model = sheetModel();
        if (row >= model.maxRows() || column >= model.maxColumns()) return false;
        ensureCapacity(row, column);
        return row < getRowCount() && column < getColumnCount();
    }

    /** 当前整行/整列选区，普通单元格选区时为 null。 */
    AxisSelection axisSelection() {
        return axisSelection;
    }

    /**
     * 选中整行或整列（0-based，含两端），不自动滚动。
     * 使用真实选择模型，因此 getSelectedRows/getSelectedColumns 可直接使用。
     */
    void selectAxis(boolean rows, int anchor, int lead) {
        if (isEditing()) {
            var editor = getCellEditor();
            if (editor != null && !editor.stopCellEditing()) return;
        }
        int limit = rows ? getRowCount() : getColumnCount();
        if (limit <= 0) return;
        AxisSelection selection = new AxisSelection(rows,
                Math.max(0, Math.min(anchor, limit - 1)),
                Math.max(0, Math.min(lead, limit - 1)));
        axisSelection = selection;
        applyAxisSelection(selection);
        repaintTableAndHeaders();
    }

    private void applyAxisSelection(AxisSelection selection) {
        int rowCount = getRowCount();
        int columnCount = getColumnCount();
        if (rowCount <= 0 || columnCount <= 0) return;
        if (selection.rows()) {
            int anchor = Math.max(0, Math.min(selection.anchor(), rowCount - 1));
            int lead = Math.max(0, Math.min(selection.lead(), rowCount - 1));
            // setSelectionInterval 保留 anchor/lead 方向，lead cell 落在 (lead, 0)
            getSelectionModel().setSelectionInterval(anchor, lead);
            var columns = getColumnModel().getSelectionModel();
            columns.setSelectionInterval(0, columnCount - 1);
            moveLeadWithoutChangingSelection(columns, 0);
        } else {
            int anchor = Math.max(0, Math.min(selection.anchor(), columnCount - 1));
            int lead = Math.max(0, Math.min(selection.lead(), columnCount - 1));
            var columns = getColumnModel().getSelectionModel();
            columns.setSelectionInterval(anchor, lead);
            var rows = getSelectionModel();
            rows.setSelectionInterval(0, rowCount - 1);
            moveLeadWithoutChangingSelection(rows, 0);
        }
    }

    private static void moveLeadWithoutChangingSelection(javax.swing.ListSelectionModel model, int lead) {
        if (model instanceof DefaultListSelectionModel defaultModel) {
            defaultModel.moveLeadSelectionIndex(lead);
        }
    }

    private void installHeaderSelection(JTableHeader header) {
        header.addMouseListener(new MouseAdapter() {
            @Override public void mousePressed(MouseEvent event) {
                if (!SwingUtilities.isLeftMouseButton(event)) return;
                Point point = event.getPoint();
                int column = header.columnAtPoint(point);
                if (column < 0 || column >= getColumnCount()) return;
                // 尺寸边缘留给列宽拖动/双击自适应，避免误选列
                if (isColumnResizeEdge(header, column, point.x)) return;
                boolean shift = event.isShiftDown();
                AxisSelection current = axisSelection;
                int anchor = shift && current != null && !current.rows()
                        ? current.anchor() : column;
                selectAxis(false, anchor, column);
            }
        });
    }

    private static boolean isColumnResizeEdge(JTableHeader header, int column, int x) {
        Rectangle rect = header.getHeaderRect(column);
        if (column > 0 && x - rect.x <= 3) return true;
        return rect.x + rect.width - x <= HEADER_RESIZE_ZONE;
    }

    private void clearAxisSelection() {
        if (axisSelection == null) return;
        axisSelection = null;
        repaintTableAndHeaders();
    }

    private void repaintTableAndHeaders() {
        repaint();
        JTableHeader header = getTableHeader();
        if (header != null) header.repaint();
    }

    private boolean syncColumnsFromModel() {
        SheetTableModel model = sheetModel();
        int target = model.getColumnCount();
        int current = getColumnModel().getColumnCount();
        if (current >= target) return false;
        boolean added = false;
        for (int column = current; column < target; column++) {
            TableColumn tableColumn = new TableColumn(column);
            tableColumn.setHeaderValue(model.getColumnName(column));
            configureColumn(tableColumn, column, model);
            getColumnModel().addColumn(tableColumn);
            added = true;
        }
        if (added) {
            invalidateColumnOffsets();
        }
        return added;
    }

    /**
     * Grows the model (and matching table rows/columns) when {@code row}/{@code column}
     * is within the edge reserve. The parameters are zero-based indices, -1 means "ignore".
     */
    private boolean ensureCapacity(int row, int column) {
        if (expanding) return false;
        SheetTableModel model = sheetModel();
        int oldRows = model.getRowCount();
        int oldColumns = model.getColumnCount();
        int maxRows = model.maxRows();
        int maxColumns = model.maxColumns();
        int needRows = oldRows;
        int needColumns = oldColumns;
        if (row >= 0 && row < maxRows && oldRows < maxRows) {
            long requested = Math.min((long) maxRows, (long) row + 1 + EDGE_MARGIN_ROWS);
            if (requested > needRows) needRows = (int) requested;
        }
        if (column >= 0 && column < maxColumns && oldColumns < maxColumns) {
            long requested = Math.min((long) maxColumns, (long) column + 1 + EDGE_MARGIN_COLUMNS);
            if (requested > needColumns) needColumns = (int) requested;
        }
        boolean columnModelStale = getColumnModel().getColumnCount() != oldColumns;
        if (needRows <= oldRows && needColumns <= oldColumns && !columnModelStale) return false;
        AxisSelection keepAxis = axisSelection;
        expanding = true;
        try {
            boolean changed = false;
            if (needRows > oldRows && model.ensureRowCount(needRows)) {
                applyNewRowHeights(oldRows, model.getRowCount());
                changed = true;
            }
            if (needColumns > oldColumns && model.ensureColumnCount(needColumns)) {
                changed = true;
            }
            if (syncColumnsFromModel()) changed = true;
            if (changed) {
                invalidateRowOffsets();
                invalidateColumnOffsets();
                revalidate();
                repaint();
                JTableHeader header = getTableHeader();
                if (header != null) {
                    header.revalidate();
                    header.repaint();
                }
            }
            if (changed && keepAxis != null) {
                // 模型扩展后重新套用选区，让整行/整列范围覆盖新增行列
                axisSelection = keepAxis;
                applyAxisSelection(keepAxis);
                repaintTableAndHeaders();
            }
            return changed;
        } finally {
            expanding = false;
        }
    }

    private void applyNewRowHeights(int oldRows, int newRows) {
        if (newRows <= oldRows) return;
        SheetTableModel model = sheetModel();
        int usedRows = model.usedRows();
        if (oldRows >= usedRows) {
            // Newly reserved rows all share the worksheet's default row height.
            int height = Math.max(1, model.rowHeightPx(oldRows));
            if (getRowHeight(oldRows) == height) return;
            for (int row = oldRows; row < newRows; row++) setRowHeight(row, height);
            return;
        }
        for (int row = oldRows; row < newRows; row++) {
            setRowHeight(row, Math.max(1, model.rowHeightPx(row)));
        }
    }

    private void ensureSelectionNearEdge() {
        if (expanding || axisSelection != null) return;
        int maxRow = getSelectionModel().getMaxSelectionIndex();
        int maxColumn = getColumnModel().getSelectionModel().getMaxSelectionIndex();
        if (maxRow < 0 && maxColumn < 0) return;
        ensureCapacity(maxRow, maxColumn);
    }

    private void ensureVisibleBounds(Rectangle bounds) {
        if (expanding || bounds == null || bounds.isEmpty()) return;
        SheetTableModel model = sheetModel();
        if (model.getRowCount() <= 0 || model.getColumnCount() <= 0) return;
        ensureRowOffsets();
        ensureColumnOffsets();
        int totalRows = rowOffsets.length - 1;
        int totalColumns = columnOffsets.length - 1;
        int totalHeight = rowOffsets[totalRows];
        int totalWidth = totalColumns <= 0 ? 0 : columnOffsets[totalColumns];
        int lastRow = -1;
        if (bounds.y < totalHeight) {
            int y = Math.min(bounds.y + bounds.height - 1, totalHeight - 1);
            if (y >= bounds.y) lastRow = rawRowAtPoint(y);
        }
        int lastColumn = -1;
        if (totalWidth > 0 && bounds.x < totalWidth) {
            int x = Math.min(bounds.x + bounds.width - 1, totalWidth - 1);
            if (x >= bounds.x) lastColumn = rawColumnAtPoint(x);
        }
        if (lastRow >= 0 || lastColumn >= 0) ensureCapacity(lastRow, lastColumn);
    }

    private JViewport findViewport() {
        Container parent = getParent();
        while (parent != null) {
            if (parent instanceof JViewport found) return found;
            parent = parent.getParent();
        }
        return null;
    }

    private void installViewportListener() {
        JViewport found = findViewport();
        if (found == viewport) return;
        if (viewport != null) viewport.removeChangeListener(viewportListener);
        viewport = found;
        if (viewport != null) viewport.addChangeListener(viewportListener);
    }

    @Override public void addNotify() {
        super.addNotify();
        installViewportListener();
    }

    @Override public void removeNotify() {
        if (viewport != null) {
            viewport.removeChangeListener(viewportListener);
            viewport = null;
        }
        super.removeNotify();
    }

    @Override public void setRowHeight(int row, int height) {
        super.setRowHeight(row, height);
        invalidateRowOffsets();
    }

    @Override public void setRowHeight(int height) {
        super.setRowHeight(height);
        invalidateRowOffsets();
    }

    private void invalidateRowOffsets() {
        rowOffsets = null;
    }

    private void invalidateColumnOffsets() {
        columnOffsets = null;
    }

    private void ensureRowOffsets() {
        int count = getRowCount();
        if (rowOffsets == null || rowOffsets.length > count + 1) {
            rowOffsets = new int[count + 1];
            for (int row = 0; row < count; row++) {
                rowOffsets[row + 1] = rowOffsets[row] + Math.max(0, getRowHeight(row));
            }
            return;
        }
        if (rowOffsets.length < count + 1) {
            int oldCount = rowOffsets.length - 1;
            int[] grown = Arrays.copyOf(rowOffsets, count + 1);
            for (int row = oldCount; row < count; row++) {
                grown[row + 1] = grown[row] + Math.max(0, getRowHeight(row));
            }
            rowOffsets = grown;
        }
    }

    private void ensureColumnOffsets() {
        int count = getColumnModel().getColumnCount();
        if (columnOffsets != null && columnOffsets.length == count + 1) return;
        columnOffsets = new int[count + 1];
        for (int column = 0; column < count; column++) {
            columnOffsets[column + 1] = columnOffsets[column]
                    + Math.max(0, getColumnModel().getColumn(column).getWidth());
        }
    }

    private int rawRowAtPoint(int y) {
        ensureRowOffsets();
        int count = rowOffsets.length - 1;
        if (y < 0 || count <= 0 || y >= rowOffsets[count]) return -1;
        int low = 0;
        int high = count - 1;
        while (low <= high) {
            int mid = (low + high) >>> 1;
            if (y < rowOffsets[mid]) {
                high = mid - 1;
            } else if (y >= rowOffsets[mid + 1]) {
                low = mid + 1;
            } else {
                return mid;
            }
        }
        return -1;
    }

    private int rawColumnAtPoint(int x) {
        ensureColumnOffsets();
        int count = columnOffsets.length - 1;
        if (x < 0 || count <= 0 || x >= columnOffsets[count]) return -1;
        int low = 0;
        int high = count - 1;
        while (low <= high) {
            int mid = (low + high) >>> 1;
            if (x < columnOffsets[mid]) {
                high = mid - 1;
            } else if (x >= columnOffsets[mid + 1]) {
                low = mid + 1;
            } else {
                return mid;
            }
        }
        return -1;
    }

    public int totalColumnWidth(int firstColumn, int lastColumn) {
        if (firstColumn > lastColumn) return 0;
        ensureColumnOffsets();
        int count = columnOffsets.length - 1;
        int first = Math.max(0, firstColumn);
        int last = Math.min(count - 1, lastColumn);
        if (first > last) return 0;
        return columnOffsets[last + 1] - columnOffsets[first];
    }

    public int totalRowHeight(int firstRow, int lastRow) {
        if (firstRow > lastRow) return 0;
        ensureRowOffsets();
        int count = rowOffsets.length - 1;
        int first = Math.max(0, firstRow);
        int last = Math.min(count - 1, lastRow);
        if (first > last) return 0;
        return rowOffsets[last + 1] - rowOffsets[first];
    }

    /**
     * Returns the horizontal space available to an unwrapped cell's text when the
     * following cells in the same row are empty (Excel-style text overflow).
     */
    public int overflowAvailableWidth(int row, int column) {
        return overflowAvailableWidth(row, column, getColumnCount() - 1);
    }

    private int overflowAvailableWidth(int row, int column, int maxColumn) {
        if (row < 0 || column < 0 || row >= getRowCount() || column >= getColumnCount()) return 0;
        int lastColumn = Math.min(getColumnCount() - 1, maxColumn);
        if (lastColumn < column) return 0;
        SheetTableModel model = sheetModel();
        if (model.mergedRangeAt(row, column) != null) return 0;
        CellValue value = model.cell(row, column);
        String text = value.displayText();
        if (text.isEmpty() || text.indexOf('\n') >= 0 || text.indexOf('\r') >= 0) return 0;
        CellStyleData style = model.styleAt(row, column);
        if (style.wrapText()) return 0;
        int ownWidth = getColumnModel().getColumn(column).getWidth();
        if (ownWidth <= 0) return 0;
        FontMetrics metrics = getFontMetrics(style.toFont(text));
        int textWidth = metrics.stringWidth(text);
        int needed = textWidth + 10;
        if (needed <= ownWidth) return 0;
        int total = ownWidth;
        for (int c = column + 1; c <= lastColumn && total < needed; c++) {
            if (model.mergedRangeAt(row, c) != null) break;
            if (!model.cell(row, c).displayText().isEmpty()) break;
            int nextWidth = getColumnModel().getColumn(c).getWidth();
            if (nextWidth <= 0) break;
            total += nextWidth;
        }
        return total > ownWidth ? Math.min(total, needed) : 0;
    }

    private final ExcelCellRenderer mergedRenderer = new ExcelCellRenderer();

    @Override
    protected void paintComponent(Graphics graphics) {
        installViewportListener();
        ensureCapacity(-1, -1);
        JViewport currentViewport = viewport;
        if (currentViewport != null) ensureVisibleBounds(currentViewport.getViewRect());
        Rectangle clip = paintClip(graphics);
        super.paintComponent(graphics);
        paintMergedCells(graphics, clip);
        paintOverflowText(graphics, clip);
        paintAxisSelection(graphics, clip);
    }

    /** 整行/整列选区：整块淡灰绿半透明遮罩 + 绿色外框，不覆盖单元格字体样式。 */
    private void paintAxisSelection(Graphics graphics, Rectangle clip) {
        AxisSelection selection = axisSelection;
        if (selection == null || clip == null || clip.isEmpty()) return;
        int rowCount = getRowCount();
        int columnCount = getColumnCount();
        if (rowCount <= 0 || columnCount <= 0) return;
        ensureRowOffsets();
        ensureColumnOffsets();
        int x;
        int y;
        int width;
        int height;
        if (selection.rows()) {
            int first = Math.max(0, Math.min(selection.first(), rowCount - 1));
            int last = Math.max(0, Math.min(selection.last(), rowCount - 1));
            x = 0;
            y = rowOffsets[first];
            width = columnOffsets[columnCount];
            height = rowOffsets[last + 1] - y;
        } else {
            int first = Math.max(0, Math.min(selection.first(), columnCount - 1));
            int last = Math.max(0, Math.min(selection.last(), columnCount - 1));
            x = columnOffsets[first];
            y = 0;
            width = columnOffsets[last + 1] - x;
            height = rowOffsets[rowCount];
        }
        if (width <= 0 || height <= 0) return;
        if (x + width <= clip.x || x >= clip.x + clip.width
                || y + height <= clip.y || y >= clip.y + clip.height) return;
        Graphics2D g = (Graphics2D) graphics.create();
        try {
            g.clipRect(clip.x, clip.y, clip.width, clip.height);
            g.setColor(AXIS_SELECTION_TINT);
            g.fillRect(x, y, width, height);
            g.setColor(XlsTheme.ACCENT);
            g.fillRect(x, y, width, 2);
            g.fillRect(x, y + height - 2, width, 2);
            g.fillRect(x, y, 2, height);
            g.fillRect(x + width - 2, y, 2, height);
        } finally {
            g.dispose();
        }
    }

    private Rectangle paintClip(Graphics graphics) {
        Rectangle clip = graphics.getClipBounds();
        if (clip == null) {
            clip = new Rectangle(0, 0, Math.max(0, getWidth()), Math.max(0, getHeight()));
        } else {
            Rectangle visible = getVisibleRect();
            if (visible != null && !visible.isEmpty()) {
                Rectangle intersection = clip.intersection(visible);
                if (!intersection.isEmpty()) clip = intersection;
            }
        }
        return clip;
    }

    private void paintMergedCells(Graphics graphics, Rectangle clip) {
        if (clip == null || clip.isEmpty()) return;
        SheetTableModel model = sheetModel();
        for (WorkbookService.MergedRange range : model.mergedRanges()) {
            int row = range.firstRow();
            int column = range.firstColumn();
            if (row < 0 || column < 0 || row >= getRowCount() || column >= getColumnCount()) continue;
            Rectangle rect = getCellRect(row, column, false);
            if (!rect.intersects(clip)) continue;
            Object value = model.getValueAt(row, column);
            java.awt.Component component = mergedRenderer.getTableCellRendererComponent(
                    this, value, isCellSelected(row, column), false, row, column);
            component.setSize(rect.width, rect.height);
            Graphics2D g = (Graphics2D) graphics.create();
            try {
                g.clipRect(rect.x, rect.y, rect.width, rect.height);
                g.translate(rect.x, rect.y);
                component.paint(g);
            } finally {
                g.dispose();
            }
        }
    }

    private void paintOverflowText(Graphics graphics, Rectangle clip) {
        if (clip == null || clip.isEmpty()) return;
        int rowCount = getRowCount();
        int columnCount = getColumnCount();
        if (rowCount <= 0 || columnCount <= 0) return;
        int firstRow = rawRowAtPoint(clip.y);
        if (firstRow < 0) firstRow = 0;
        int lastRow = rawRowAtPoint(clip.y + clip.height - 1);
        if (lastRow < 0) lastRow = rowCount - 1;
        lastRow = Math.min(lastRow, rowCount - 1);
        if (firstRow > lastRow) return;
        int firstColumn = rawColumnAtPoint(clip.x);
        if (firstColumn < 0) firstColumn = 0;
        int lastColumn = rawColumnAtPoint(clip.x + clip.width - 1);
        if (lastColumn < 0) lastColumn = columnCount - 1;
        lastColumn = Math.min(lastColumn, columnCount - 1);
        if (firstColumn > lastColumn) return;
        int clipLeft = clip.x;
        int clipRight = clip.x + clip.width;
        SheetTableModel model = sheetModel();
        for (int row = firstRow; row <= lastRow; row++) {
            int startColumn = firstColumn;
            // An overflowing cell may start just left of the visible clip (e.g. partial repaint
            // after horizontal scrolling); look back over empty cells only.
            for (int steps = 0; steps < OVERFLOW_LOOKBACK_COLUMNS && startColumn > 0; steps++) {
                if (model.mergedRangeAt(row, startColumn) != null) break;
                if (!model.cell(row, startColumn).displayText().isEmpty()) break;
                startColumn--;
            }
            for (int column = startColumn; column <= lastColumn; column++) {
                int scanLast = Math.min(columnCount - 1, Math.max(lastColumn, column + 1));
                int available = overflowAvailableWidth(row, column, scanLast);
                if (available <= 0) continue;
                Rectangle cell = super.getCellRect(row, column, false);
                int paintWidth = Math.min(available, getWidth() - cell.x);
                if (paintWidth <= 0) continue;
                if (cell.x + paintWidth <= clipLeft || cell.x >= clipRight) continue;
                CellValue value = model.cell(row, column);
                String text = value.displayText();
                CellStyleData style = model.styleAt(row, column);
                Graphics2D g = (Graphics2D) graphics.create();
                try {
                    g.clipRect(cell.x, cell.y, paintWidth, cell.height);
                    g.setFont(style.toFont(text));
                    g.setColor(style.foreground());
                    FontMetrics metrics = g.getFontMetrics();
                    int x = cell.x + 4;
                    if (style.horizontalAlignment() == SwingConstants.CENTER) {
                        x = cell.x + Math.max(4, (available - metrics.stringWidth(text)) / 2);
                    } else if (style.horizontalAlignment() == SwingConstants.RIGHT) {
                        x = cell.x + Math.max(4, cell.width - 4 - metrics.stringWidth(text));
                    }
                    int y;
                    if (style.verticalAlignment() == SwingConstants.TOP) {
                        y = cell.y + 2 + metrics.getAscent();
                    } else if (style.verticalAlignment() == SwingConstants.BOTTOM) {
                        y = cell.y + cell.height - 2 - metrics.getDescent();
                    } else {
                        y = cell.y + (cell.height - metrics.getHeight()) / 2 + metrics.getAscent();
                    }
                    g.drawString(text, x, y);
                } finally {
                    g.dispose();
                }
            }
        }
    }

    @Override
    public Rectangle getCellRect(int row, int column, boolean includeSpacing) {
        if (row < 0 || column < 0 || row >= getRowCount() || column >= getColumnCount()) {
            return super.getCellRect(row, column, includeSpacing);
        }
        ensureRowOffsets();
        ensureColumnOffsets();
        if (row >= rowOffsets.length - 1 || column >= columnOffsets.length - 1) {
            return super.getCellRect(row, column, includeSpacing);
        }
        Rectangle base = new Rectangle(columnOffsets[column],
                rowOffsets[row],
                columnOffsets[column + 1] - columnOffsets[column],
                rowOffsets[row + 1] - rowOffsets[row]);
        if (!includeSpacing) {
            Dimension spacing = getIntercellSpacing();
            if (spacing.width != 0 || spacing.height != 0) {
                base.x += spacing.width / 2;
                base.y += spacing.height / 2;
                base.width -= spacing.width;
                base.height -= spacing.height;
            }
        }
        WorkbookService.MergedRange range = sheetModel().mergedRangeAt(row, column);
        if (range == null || !range.isAnchor(row, column)) {
            return base;
        }
        Rectangle expanded = new Rectangle(base.x, base.y, base.width, base.height);
        int lastColumn = Math.min(range.lastColumn(), columnOffsets.length - 2);
        int lastRow = Math.min(range.lastRow(), rowOffsets.length - 2);
        int firstColumn = Math.max(0, Math.min(range.firstColumn(), lastColumn));
        int firstRow = Math.max(0, Math.min(range.firstRow(), lastRow));
        expanded.width = columnOffsets[lastColumn + 1] - columnOffsets[firstColumn];
        expanded.height = rowOffsets[lastRow + 1] - rowOffsets[firstRow];
        return expanded;
    }

    @Override
    public int columnAtPoint(Point point) {
        int row = rawRowAtPoint(point.y);
        int column = rawColumnAtPoint(point.x);
        if (row < 0 || column < 0) return column;
        WorkbookService.MergedRange range = sheetModel().mergedRangeAt(row, column);
        return range == null ? column : range.firstColumn();
    }

    @Override
    public int rowAtPoint(Point point) {
        int row = rawRowAtPoint(point.y);
        int column = rawColumnAtPoint(point.x);
        if (row < 0 || column < 0) return row;
        WorkbookService.MergedRange range = sheetModel().mergedRangeAt(row, column);
        return range == null ? row : range.firstRow();
    }

    @Override
    public void changeSelection(int rowIndex, int columnIndex, boolean toggle, boolean extend) {
        // 普通单元格点击/键盘移动退出整行整列选区
        clearAxisSelection();
        if (rowIndex >= 0 || columnIndex >= 0) ensureCapacity(rowIndex, columnIndex);
        if (rowIndex >= 0 && columnIndex >= 0
                && rowIndex < getRowCount() && columnIndex < getColumnCount()) {
            WorkbookService.MergedRange range = sheetModel().mergedRangeAt(rowIndex, columnIndex);
            if (range != null) {
                rowIndex = range.firstRow();
                columnIndex = range.firstColumn();
            }
        }
        super.changeSelection(rowIndex, columnIndex, toggle, extend);
    }

    @Override
    public void clearSelection() {
        boolean hadAxis = axisSelection != null;
        axisSelection = null;
        super.clearSelection();
        if (hadAxis) repaintTableAndHeaders();
    }

    @Override
    public void selectAll() {
        clearAxisSelection();
        super.selectAll();
    }

    @Override
    public void setRowSelectionInterval(int index0, int index1) {
        clearAxisSelection();
        ensureCapacity(Math.max(index0, index1), -1);
        super.setRowSelectionInterval(index0, index1);
    }

    @Override
    public void setColumnSelectionInterval(int index0, int index1) {
        clearAxisSelection();
        ensureCapacity(-1, Math.max(index0, index1));
        super.setColumnSelectionInterval(index0, index1);
    }

    @Override
    public String getToolTipText(MouseEvent event) {
        int row = rowAtPoint(event.getPoint());
        int column = columnAtPoint(event.getPoint());
        if (row < 0 || column < 0) return null;
        CellValue value = sheetModel().cell(row, column);
        if (value.displayText().isEmpty() && value.editText().isEmpty()) return null;
        String text = Objects.equals(value.displayText(), value.editText())
                ? value.displayText()
                : "公式/原值：" + value.editText() + "\n显示值：" + value.displayText();
        return CellPreview.tooltip(text);
    }
}
