package com.csuftt.xlseditor;

import javax.swing.BorderFactory;
import javax.swing.JLabel;
import javax.swing.JTable;
import javax.swing.SwingConstants;
import javax.swing.border.Border;
import javax.swing.border.EmptyBorder;
import javax.swing.border.MatteBorder;
import javax.swing.table.TableCellRenderer;
import java.awt.Component;

/** WPS-like light column header with a subtle green highlight for the selected column. */
final class ExcelHeaderRenderer extends JLabel implements TableCellRenderer {
    private static final Border BASE_BORDER = new MatteBorder(0, 0, 1, 1, XlsTheme.BORDER);
    private static final Border PADDING = new EmptyBorder(3, 6, 3, 6);
    private static final Border SELECTED_BORDER = new MatteBorder(0, 0, 2, 1, XlsTheme.ACCENT);

    ExcelHeaderRenderer() {
        setOpaque(true);
        setHorizontalAlignment(SwingConstants.CENTER);
        setFont(XlsTheme.UI_FONT);
        setForeground(XlsTheme.TEXT);
    }

    @Override
    public Component getTableCellRendererComponent(JTable table, Object value, boolean isSelected,
                                                     boolean hasFocus, int row, int column) {
        setText(value == null ? "" : value.toString());
        boolean selectedColumn = isSelectedColumn(table, column);
        setBackground(selectedColumn ? XlsTheme.ACCENT_SOFT : XlsTheme.HEADER_BACKGROUND);
        setForeground(selectedColumn ? XlsTheme.ACCENT : XlsTheme.TEXT);
        setBorder(selectedColumn ? combine(SELECTED_BORDER, PADDING) : combine(BASE_BORDER, PADDING));
        return this;
    }

    private static boolean isSelectedColumn(JTable table, int column) {
        if (table == null) return false;
        if (table instanceof MergedCellTable mergedTable) {
            MergedCellTable.AxisSelection axis = mergedTable.axisSelection();
            if (axis != null) {
                // 仅高亮对应的整列选区范围；整行选区不高亮列号
                return !axis.rows() && column >= axis.first() && column <= axis.last();
            }
        }
        return table.getSelectedColumn() == column;
    }

    private static Border combine(Border outer, Border inner) {
        return BorderFactory.createCompoundBorder(outer, inner);
    }
}
