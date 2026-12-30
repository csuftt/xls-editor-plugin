package com.csuftt.xlseditor;

import javax.swing.AbstractAction;
import javax.swing.BorderFactory;
import javax.swing.JButton;
import javax.swing.JComponent;
import javax.swing.JLabel;
import javax.swing.JMenuItem;
import javax.swing.JPanel;
import javax.swing.JPopupMenu;
import javax.swing.JSeparator;
import javax.swing.JTextField;
import javax.swing.KeyStroke;
import javax.swing.MenuSelectionManager;
import javax.swing.SwingUtilities;
import javax.swing.border.EmptyBorder;
import javax.swing.border.LineBorder;
import javax.swing.event.DocumentEvent;
import javax.swing.event.DocumentListener;
import javax.swing.event.PopupMenuEvent;
import javax.swing.event.PopupMenuListener;
import javax.swing.plaf.basic.BasicMenuItemUI;
import java.awt.BorderLayout;
import java.awt.Color;
import java.awt.Component;
import java.awt.Dimension;
import java.awt.FlowLayout;
import java.awt.Point;
import java.awt.event.ActionEvent;
import java.awt.event.FocusAdapter;
import java.awt.event.FocusEvent;
import java.awt.event.KeyEvent;
import java.util.ArrayList;
import java.util.List;
import java.util.function.BooleanSupplier;

/**
 * 表头与单元格共用的浅色右键菜单。
 * 行号/列标题以及整行整列选区使用 WPS 风格的数量可调菜单；普通单元格保留旧菜单。
 */
final class SheetPopupMenu extends JPopupMenu {
    interface Handler {
        void change(boolean rows, int index, int count, boolean insert);
    }

    private static final Color ERROR_TEXT = new Color(0xB3261E);
    private static final String CANCEL_ACTION = "xls-popup-cancel";
    private static final String CONFIRM_ACTION = "xls-popup-confirm";

    private final MergedCellTable table;
    private final SheetRowHeader rowHeader;
    private final BooleanSupplier editable;
    private final Handler handler;
    private final List<CountControl> controls = new ArrayList<>();
    private JTextField firstField;
    private JLabel errorLabel;
    private JPanel errorPanel;

    SheetPopupMenu(MergedCellTable table, SheetRowHeader rowHeader, BooleanSupplier editable, Handler handler) {
        this.table = table;
        this.rowHeader = rowHeader;
        this.editable = editable;
        this.handler = handler;
        setBackground(XlsTheme.SURFACE);
        setBorder(BorderFactory.createCompoundBorder(
                BorderFactory.createLineBorder(XlsTheme.BORDER),
                BorderFactory.createEmptyBorder(5, 0, 5, 0)));
        // 可聚焦后 BasicPopupMenuUI 才会安装键盘处理；菜单内输入框才能正常获得焦点。
        setFocusable(true);
        setRequestFocusEnabled(true);
        installPopupKeyBindings();
        addPopupMenuListener(new PopupMenuListener() {
            @Override public void popupMenuWillBecomeVisible(PopupMenuEvent e) {
                SwingUtilities.invokeLater(SheetPopupMenu.this::focusInitialField);
            }

            @Override public void popupMenuWillBecomeInvisible(PopupMenuEvent e) { }

            @Override public void popupMenuCanceled(PopupMenuEvent e) { }
        });
        table.setComponentPopupMenu(this);
        table.getTableHeader().setComponentPopupMenu(this);
        rowHeader.setComponentPopupMenu(this);
    }

    private void installPopupKeyBindings() {
        KeyStroke escape = KeyStroke.getKeyStroke(KeyEvent.VK_ESCAPE, 0);
        getInputMap(JComponent.WHEN_FOCUSED).put(escape, CANCEL_ACTION);
        getInputMap(JComponent.WHEN_ANCESTOR_OF_FOCUSED_COMPONENT).put(escape, CANCEL_ACTION);
        getActionMap().put(CANCEL_ACTION, new AbstractAction() {
            @Override public void actionPerformed(ActionEvent e) { cancelPopup(); }
        });
    }

    @Override public void show(Component invoker, int x, int y) {
        if (prepare(invoker, new Point(x, y))) super.show(invoker, x, y);
    }

    boolean prepare(Component invoker, Point point) {
        resetMenu();
        if (point == null) return false;
        if (invoker == rowHeader) return prepareRowHeader(point);
        if (invoker == table.getTableHeader()) return prepareColumnHeader(point);
        return prepareBody(point);
    }

    private void resetMenu() {
        controls.clear();
        firstField = null;
        errorLabel = null;
        errorPanel = null;
        removeAll();
    }

    private boolean prepareRowHeader(Point point) {
        int row = table.rowAtPoint(new Point(-1, point.y));
        if (row < 0 || row >= table.getRowCount()) return false;
        MergedCellTable.AxisSelection axis = table.axisSelection();
        if (!validAxis(axis, true) || row < axis.first() || row > axis.last()) {
            // 在选区之外右键时改为选中点击的这一行；选区之内保留整个整行选区。
            table.selectAxis(true, row, row);
            axis = table.axisSelection();
        }
        return validAxis(axis, true) && buildAxisMenu(axis);
    }

    private boolean prepareColumnHeader(Point point) {
        int column = table.getTableHeader().columnAtPoint(point);
        if (column < 0 || column >= table.getColumnCount()) return false;
        MergedCellTable.AxisSelection axis = table.axisSelection();
        if (!validAxis(axis, false) || column < axis.first() || column > axis.last()) {
            // 在选区之外右键时改为选中点击的这一列；选区之内保留整个整列选区。
            table.selectAxis(false, column, column);
            axis = table.axisSelection();
        }
        return validAxis(axis, false) && buildAxisMenu(axis);
    }

    private boolean prepareBody(Point point) {
        int row = table.rowAtPoint(point);
        int column = table.columnAtPoint(point);
        if (row < 0 || column < 0 || row >= table.getRowCount() || column >= table.getColumnCount()) {
            return false;
        }
        MergedCellTable.AxisSelection axis = table.axisSelection();
        if (axis != null) {
            if (axis.rows() && validAxis(axis, true) && row >= axis.first() && row <= axis.last()) {
                return buildAxisMenu(axis);
            }
            if (!axis.rows() && validAxis(axis, false) && column >= axis.first() && column <= axis.last()) {
                return buildAxisMenu(axis);
            }
        }
        // 在轴选区外右键会转换为普通单格操作，不再保留旧的整行/整列范围。
        table.changeSelection(row, column, false, false);
        buildCellMenu(row, column, editable.getAsBoolean());
        return true;
    }

    private boolean validAxis(MergedCellTable.AxisSelection axis, boolean rows) {
        if (axis == null || axis.rows() != rows) return false;
        int limit = rows ? table.getRowCount() : table.getColumnCount();
        return axis.first() >= 0 && axis.last() >= axis.first() && axis.last() < limit;
    }

    private boolean buildAxisMenu(MergedCellTable.AxisSelection axis) {
        boolean rows = axis.rows();
        int first = axis.first();
        int last = axis.last();
        int count = axis.count();
        if (count <= 0) return false;
        boolean enabled = editable.getAsBoolean();

        String summary = (rows ? "已选" + axisRange(true, first, last)
                : "已选 " + axisRange(false, first, last))
                + "（共 " + count + (rows ? " 行）" : " 列）");
        if (!enabled) summary += " · 只读";
        JLabel summaryLabel = new JLabel(summary);
        summaryLabel.setFont(XlsTheme.UI_BOLD);
        summaryLabel.setForeground(enabled ? XlsTheme.TEXT : XlsTheme.MUTED);
        summaryLabel.putClientProperty("xls.role", "selection-summary");
        JPanel summaryPanel = new JPanel(new BorderLayout());
        summaryPanel.setOpaque(false);
        summaryPanel.setBorder(new EmptyBorder(2, 12, 4, 12));
        summaryPanel.add(summaryLabel, BorderLayout.CENTER);
        add(summaryPanel);

        addInsertControl(rows, first, true, count, enabled,
                rows ? "在上方插入行" : "在左侧插入列", "insert-before");
        addInsertControl(rows, last + 1, true, count, enabled,
                rows ? "在下方插入行" : "在右侧插入列", "insert-after");

        addSeparatorLine();

        JMenuItem delete = item(deleteText(rows, first, last, count), rows, first, count, false, enabled);
        delete.putClientProperty("xls.role", "delete-selection");
        delete.putClientProperty("xls.axis", rows ? "rows" : "columns");
        delete.putClientProperty("xls.count", count);

        errorPanel = new JPanel(new BorderLayout());
        errorPanel.setOpaque(false);
        errorPanel.setBorder(new EmptyBorder(2, 12, 2, 12));
        errorLabel = new JLabel();
        errorLabel.setFont(XlsTheme.UI_FONT);
        errorLabel.setForeground(ERROR_TEXT);
        errorLabel.putClientProperty("xls.role", "error");
        errorPanel.add(errorLabel, BorderLayout.CENTER);
        errorPanel.setVisible(false);
        add(errorPanel);
        return true;
    }

    private static String axisRange(boolean rows, int first, int last) {
        if (rows) {
            return first == last
                    ? "第 " + (first + 1) + " 行"
                    : "第 " + (first + 1) + "-" + (last + 1) + " 行";
        }
        return first == last
                ? SheetTableModel.columnName(first) + " 列"
                : SheetTableModel.columnName(first) + "-" + SheetTableModel.columnName(last) + " 列";
    }

    private static String deleteText(boolean rows, int first, int last, int count) {
        if (rows) {
            return "删除" + axisRange(true, first, last) + "（" + count + " 行）";
        }
        return "删除 " + axisRange(false, first, last) + "（" + count + " 列）";
    }

    private void addInsertControl(boolean rows, int index, boolean insert, int defaultCount,
                                  boolean enabled, String title, String role) {
        int limit = insertLimit(rows, index);
        CountControl control = new CountControl(rows, index, insert, defaultCount, limit, enabled);
        controls.add(control);
        if (firstField == null) firstField = control.field;

        JPanel panel = new JPanel(new BorderLayout(4, 0));
        panel.setOpaque(false);
        panel.setBorder(new EmptyBorder(2, 8, 2, 8));
        panel.putClientProperty("xls.role", role);
        panel.putClientProperty("xls.axis", rows ? "rows" : "columns");

        JLabel titleLabel = new JLabel(title);
        titleLabel.setFont(XlsTheme.UI_FONT);
        titleLabel.setForeground(enabled ? XlsTheme.TEXT : XlsTheme.DISABLED);
        panel.add(titleLabel, BorderLayout.WEST);

        JPanel actions = new JPanel(new FlowLayout(FlowLayout.RIGHT, 3, 0));
        actions.setOpaque(false);
        actions.add(control.minusButton);
        actions.add(control.field);
        actions.add(control.plusButton);
        actions.add(control.confirmButton);
        panel.add(actions, BorderLayout.CENTER);
        add(panel);
    }

    private int insertLimit(boolean rows, int index) {
        SheetTableModel model = table.sheetModel();
        int max = rows ? model.maxRows() : model.maxColumns();
        int used = rows ? model.usedRows() : model.usedColumns();
        // 插入点之后已有内容会被平移，因此需要同时给平移后的末尾留出格式上限空间。
        long limit = (long) max - Math.max(used, Math.max(0, index));
        if (limit <= 0) return 0;
        return (int) Math.min(Integer.MAX_VALUE, limit);
    }

    private void buildCellMenu(int row, int column, boolean enabled) {
        item("在上方插入行", true, row, 1, true, enabled);
        item("在下方插入行", true, row + 1, 1, true, enabled);
        item("删除第 " + (row + 1) + " 行", true, row, 1, false, enabled);
        addSeparatorLine();
        item("在左侧插入列", false, column, 1, true, enabled);
        item("在右侧插入列", false, column + 1, 1, true, enabled);
        item("删除 " + SheetTableModel.columnName(column) + " 列", false, column, 1, false, enabled);
    }

    private JMenuItem item(String title, boolean rows, int index, int count, boolean insert, boolean enabled) {
        JMenuItem item = add(title);
        item.setUI(new BasicMenuItemUI() {
            @Override protected void installDefaults() {
                super.installDefaults();
                selectionBackground = XlsTheme.ACCENT_SOFT;
                selectionForeground = XlsTheme.ACCENT;
                disabledForeground = XlsTheme.DISABLED;
            }
        });
        item.setFont(XlsTheme.UI_FONT);
        item.setForeground(XlsTheme.TEXT);
        item.setBackground(XlsTheme.SURFACE);
        item.setBorder(BorderFactory.createEmptyBorder(6, 12, 6, 20));
        item.setEnabled(enabled);
        item.addActionListener(e -> {
            if (!editable.getAsBoolean()) return;
            handler.change(rows, index, count, insert);
            closePopup();
        });
        return item;
    }

    private void addSeparatorLine() {
        JPanel wrapper = new JPanel(new BorderLayout());
        wrapper.setOpaque(false);
        wrapper.setBorder(new EmptyBorder(3, 0, 3, 0));
        JSeparator line = new JSeparator(JSeparator.HORIZONTAL);
        line.setForeground(XlsTheme.BORDER);
        line.setBackground(XlsTheme.SURFACE);
        wrapper.add(line, BorderLayout.CENTER);
        wrapper.setMaximumSize(new Dimension(Integer.MAX_VALUE, 7));
        add(wrapper);
    }

    private void focusInitialField() {
        if (!isVisible()) return;
        JTextField target = firstField;
        if (target != null && target.isEnabled() && target.isEditable()) {
            target.requestFocusInWindow();
            target.selectAll();
        } else {
            requestFocusInWindow();
        }
    }

    void cancelPopup() {
        closePopup();
    }

    private void closePopup() {
        MenuSelectionManager.defaultManager().clearSelectedPath();
        setVisible(false);
    }

    private void showError(String message) {
        if (errorPanel == null || errorLabel == null) return;
        errorLabel.setText(message);
        if (errorPanel.isVisible()) return;
        errorPanel.setVisible(true);
        revalidate();
        if (isShowing()) pack();
    }

    private void clearError() {
        if (errorPanel == null || !errorPanel.isVisible()) return;
        errorLabel.setText("");
        errorPanel.setVisible(false);
        revalidate();
        if (isShowing()) pack();
    }

    /** 返回 null 表示合法；否则返回可直接展示给用户的中文校验提示。 */
    private static String validationMessage(String raw, int limit, boolean rows) {
        String text = raw == null ? "" : raw.trim();
        if (text.isEmpty()) {
            return "请输入要插入的" + (rows ? "行" : "列") + "数";
        }
        if (!isAsciiDigits(text)) {
            return "请输入有效的正整数";
        }
        long value = parseCount(text);
        if (value < 0) {
            return "输入数量过大，请重新输入";
        }
        if (value <= 0) {
            return "插入数量必须大于 0";
        }
        if (limit <= 0) {
            return rows ? "已达到工作表最大行数，无法插入" : "已达到工作表最大列数，无法插入";
        }
        if (value > limit) {
            return (rows ? "超出工作表最大行数，最多可插入 " : "超出工作表最大列数，最多可插入 ")
                    + limit + (rows ? " 行" : " 列");
        }
        return null;
    }

    private static boolean isAsciiDigits(String text) {
        for (int i = 0; i < text.length(); i++) {
            char c = text.charAt(i);
            if (c < '0' || c > '9') return false;
        }
        return !text.isEmpty();
    }

    /** 解析非负整数；非法或溢出返回 -1。 */
    private static long parseCount(String raw) {
        if (raw == null) return -1;
        String text = raw.trim();
        if (text.isEmpty() || !isAsciiDigits(text)) return -1;
        long value = 0;
        for (int i = 0; i < text.length(); i++) {
            int digit = text.charAt(i) - '0';
            if (value > (Long.MAX_VALUE - digit) / 10) return -1;
            value = value * 10 + digit;
        }
        return value;
    }

    private JButton compactButton(String text, String tooltip, boolean enabled) {
        JButton button = new JButton(text);
        XlsTheme.styleButton(button);
        button.setFont(XlsTheme.UI_FONT);
        button.setFocusable(false);
        button.setToolTipText(tooltip);
        button.setEnabled(enabled);
        button.setMargin(new java.awt.Insets(0, 0, 0, 0));
        button.setBorder(BorderFactory.createCompoundBorder(
                new LineBorder(XlsTheme.BORDER, 1, true),
                new EmptyBorder(1, 4, 1, 4)));
        return button;
    }

    /** 一行“插入位置 + 数量微调 + 确定”的控件。 */
    record CountInfo(JTextField field, JButton confirm) { }

    CountInfo countInfoForTest(boolean rows, boolean insert) {
        for (CountControl control : controls) {
            if (control.rows == rows && control.insert == insert) return new CountInfo(control.field, control.confirmButton);
        }
        return null;
    }

    private final class CountControl {
        private final boolean rows;
        private final boolean insert;
        private final int index;
        private final int limit;
        private final int defaultValue;
        private final JTextField field;
        private final JButton minusButton;
        private final JButton plusButton;
        private final JButton confirmButton;

        CountControl(boolean rows, int index, boolean insert, int defaultCount, int limit, boolean enabled) {
            this.rows = rows;
            this.insert = insert;
            this.index = index;
            this.limit = limit;
            this.defaultValue = Math.max(1, defaultCount);

            field = new JTextField(Integer.toString(defaultCount), 5);
            field.setFont(XlsTheme.UI_FONT);
            field.setForeground(XlsTheme.TEXT);
            field.setBackground(XlsTheme.SURFACE);
            field.setDisabledTextColor(XlsTheme.DISABLED);
            field.setCaretColor(XlsTheme.TEXT);
            field.setSelectionColor(XlsTheme.TEXT_SELECTION);
            field.setSelectedTextColor(XlsTheme.TEXT);
            field.setHorizontalAlignment(JTextField.CENTER);
            field.setPreferredSize(new Dimension(58, 24));
            field.setMinimumSize(new Dimension(58, 24));
            field.setBorder(BorderFactory.createCompoundBorder(
                    new LineBorder(XlsTheme.BORDER, 1, true),
                    new EmptyBorder(2, 4, 2, 4)));
            field.setEnabled(enabled);
            field.setEditable(enabled);
            field.setFocusable(enabled);
            field.putClientProperty("xls.role", "insert-count");
            field.putClientProperty("xls.axis", rows ? "rows" : "columns");
            field.putClientProperty("xls.index", index);
            field.putClientProperty("xls.insert", insert);

            minusButton = compactButton("-", rows ? "减少插入行数" : "减少插入列数", enabled);
            minusButton.setPreferredSize(new Dimension(24, 24));
            minusButton.setMinimumSize(new Dimension(24, 24));
            minusButton.putClientProperty("xls.role", "count-decrease");

            plusButton = compactButton("+", rows ? "增加插入行数" : "增加插入列数", enabled);
            plusButton.setPreferredSize(new Dimension(24, 24));
            plusButton.setMinimumSize(new Dimension(24, 24));
            plusButton.putClientProperty("xls.role", "count-increase");

            confirmButton = compactButton("确定", rows ? "确认插入行" : "确认插入列", enabled);
            confirmButton.setPreferredSize(new Dimension(46, 24));
            confirmButton.setMinimumSize(new Dimension(46, 24));
            confirmButton.putClientProperty("xls.role", "insert-confirm");

            field.addActionListener(e -> confirm());
            minusButton.addActionListener(e -> adjust(-1));
            plusButton.addActionListener(e -> adjust(1));
            confirmButton.addActionListener(e -> confirm());
            field.getDocument().addDocumentListener(new DocumentListener() {
                @Override public void insertUpdate(DocumentEvent e) { onTextChanged(); }
                @Override public void removeUpdate(DocumentEvent e) { onTextChanged(); }
                @Override public void changedUpdate(DocumentEvent e) { onTextChanged(); }
            });
            field.addFocusListener(new FocusAdapter() {
                @Override public void focusGained(FocusEvent e) {
                    SwingUtilities.invokeLater(field::selectAll);
                }
            });
            field.getInputMap(JComponent.WHEN_FOCUSED)
                    .put(KeyStroke.getKeyStroke(KeyEvent.VK_ESCAPE, 0), CANCEL_ACTION);
            field.getInputMap(JComponent.WHEN_FOCUSED)
                    .put(KeyStroke.getKeyStroke(KeyEvent.VK_ENTER, 0), CONFIRM_ACTION);
            field.getActionMap().put(CANCEL_ACTION, new AbstractAction() {
                @Override public void actionPerformed(ActionEvent e) { cancelPopup(); }
            });
            field.getActionMap().put(CONFIRM_ACTION, new AbstractAction() {
                @Override public void actionPerformed(ActionEvent e) { confirm(); }
            });
            updateBounds();
        }

        private void onTextChanged() {
            clearError();
            updateBounds();
        }

        private void updateBounds() {
            boolean writable = editable.getAsBoolean() && field.isEnabled();
            long parsed = parseCount(field.getText());
            minusButton.setEnabled(writable && limit > 0 && (parsed < 0 || parsed > 1));
            plusButton.setEnabled(writable && limit > 1 && (parsed < 0 || parsed < limit));
            confirmButton.setEnabled(writable);
        }

        private void adjust(int delta) {
            if (!editable.getAsBoolean() || !field.isEnabled()) return;
            long current = parseCount(field.getText());
            if (current < 0) {
                current = Math.max(1, Math.min(Math.max(1, limit), defaultValue));
            }
            long next = current + delta;
            if (limit > 0) next = Math.min(next, limit);
            next = Math.max(1, next);
            field.setText(Long.toString(next));
            if (isShowing()) field.requestFocusInWindow();
        }

        private void confirm() {
            if (!editable.getAsBoolean() || !field.isEnabled()) {
                showError("当前为只读状态，无法" + (rows ? "插入行" : "插入列"));
                return;
            }
            String message = validationMessage(field.getText(), limit, rows);
            if (message != null) {
                showError(message);
                if (field.isShowing()) {
                    field.requestFocusInWindow();
                    field.selectAll();
                }
                return;
            }
            clearError();
            int count = (int) parseCount(field.getText());
            handler.change(rows, index, count, true);
            closePopup();
        }
    }
}
