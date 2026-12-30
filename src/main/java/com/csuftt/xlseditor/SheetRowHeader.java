package com.csuftt.xlseditor;

import javax.swing.JComponent;
import javax.swing.SwingUtilities;
import java.awt.Cursor;
import java.awt.Dimension;
import java.awt.FontMetrics;
import java.awt.Graphics;
import java.awt.Graphics2D;
import java.awt.Point;
import java.awt.RenderingHints;
import java.awt.event.MouseAdapter;
import java.awt.event.MouseEvent;

/** Variable-height row-number header, also supporting row-height drag and auto-fit. */
public final class SheetRowHeader extends JComponent {
    public interface Listener {
        void commitRowHeight(int row, int oldHeightPx, int newHeightPx);
        void autoFitRow(int row);
    }

    private static final int RESIZE_ZONE = 4;

    private final MergedCellTable table;
    private final Listener listener;
    private int resizingRow = -1;
    private int dragStartY;
    private int dragStartHeight;

    public SheetRowHeader(MergedCellTable table, Listener listener) {
        this.table = table;
        this.listener = listener;
        setOpaque(true);
        MouseAdapter mouse = new MouseAdapter() {
            @Override public void mousePressed(MouseEvent event) {
                if (!SwingUtilities.isLeftMouseButton(event)) return;
                int row = resizeRowAt(event.getY());
                if (row >= 0) {
                    // 尺寸边缘只用于拖动行高/双击自适应，不触发行选区
                    resizingRow = row;
                    dragStartY = event.getY();
                    dragStartHeight = table.getRowHeight(row);
                    return;
                }
                int clicked = table.rowAtPoint(new Point(-1, event.getY()));
                if (clicked < 0) return;
                MergedCellTable.AxisSelection current = table.axisSelection();
                int anchor = event.isShiftDown() && current != null && current.rows()
                        ? current.anchor() : clicked;
                table.selectAxis(true, anchor, clicked);
            }

            @Override public void mouseDragged(MouseEvent event) {
                if (resizingRow < 0) return;
                int height = Math.max(16, dragStartHeight + event.getY() - dragStartY);
                table.setRowHeight(resizingRow, height);
                revalidate();
                repaint();
            }

            @Override public void mouseReleased(MouseEvent event) {
                if (resizingRow < 0) return;
                int row = resizingRow;
                int newHeight = table.getRowHeight(row);
                resizingRow = -1;
                if (newHeight != dragStartHeight && listener != null) {
                    listener.commitRowHeight(row, dragStartHeight, newHeight);
                }
            }

            @Override public void mouseMoved(MouseEvent event) {
                setCursor(resizeRowAt(event.getY()) >= 0
                        ? Cursor.getPredefinedCursor(Cursor.N_RESIZE_CURSOR)
                        : Cursor.getDefaultCursor());
            }

            @Override public void mouseClicked(MouseEvent event) {
                if (SwingUtilities.isLeftMouseButton(event) && event.getClickCount() == 2) {
                    int row = resizeRowAt(event.getY());
                    if (row >= 0 && listener != null) {
                        listener.autoFitRow(row);
                    }
                }
            }
        };
        addMouseListener(mouse);
        addMouseMotionListener(mouse);
        // 整行/整列选区变化时同步刷新行号高亮范围
        table.getSelectionModel().addListSelectionListener(event -> repaint());
        table.getColumnModel().getSelectionModel().addListSelectionListener(event -> repaint());
    }

    private int resizeRowAt(int y) {
        int row = table.rowAtPoint(new Point(-1, y));
        if (row < 0) return -1;
        int top = table.totalRowHeight(0, row - 1);
        if (y - top <= RESIZE_ZONE) return row - 1;
        return top + table.getRowHeight(row) - y <= RESIZE_ZONE ? row : -1;
    }

    @Override public Dimension getPreferredSize() {
        int height = table.totalRowHeight(0, table.getRowCount() - 1);
        return new Dimension(48, Math.max(1, height));
    }

    @Override protected void paintComponent(Graphics graphics) {
        Graphics2D g = (Graphics2D) graphics.create();
        try {
            g.setRenderingHint(RenderingHints.KEY_TEXT_ANTIALIASING,
                    RenderingHints.VALUE_TEXT_ANTIALIAS_ON);
            g.setColor(XlsTheme.HEADER_BACKGROUND);
            g.fillRect(0, 0, getWidth(), getHeight());
            g.setFont(XlsTheme.UI_FONT);
            FontMetrics metrics = g.getFontMetrics();
            int clipTop = g.getClipBounds() == null ? 0 : Math.max(0, g.getClipBounds().y);
            int first = table.rowAtPoint(new Point(-1, clipTop));
            if (first < 0) return;
            int y = table.totalRowHeight(0, first - 1);
            int clipBottom = g.getClipBounds() == null
                    ? getHeight()
                    : g.getClipBounds().y + g.getClipBounds().height;
            MergedCellTable.AxisSelection axis = table.axisSelection();
            for (int row = first; row < table.getRowCount() && y <= clipBottom; row++) {
                int height = table.getRowHeight(row);
                boolean selected;
                boolean rangeEnd;
                if (axis != null) {
                    // 仅高亮对应的整行选区范围；整列选区不高亮行号
                    selected = axis.rows() && row >= axis.first() && row <= axis.last();
                    rangeEnd = selected && row == axis.last();
                } else {
                    selected = table.isRowSelected(row);
                    rangeEnd = selected;
                }
                if (selected) {
                    g.setColor(XlsTheme.ACCENT_SOFT);
                    g.fillRect(0, y, getWidth() - 1, height);
                }
                g.setColor(XlsTheme.BORDER);
                g.drawLine(0, y + height - 1, getWidth() - 1, y + height - 1);
                if (selected && rangeEnd) {
                    g.setColor(XlsTheme.ACCENT);
                    g.fillRect(0, y + Math.max(0, height - 2), getWidth() - 1, 2);
                }
                if (height >= metrics.getHeight()) {
                    g.setColor(selected ? XlsTheme.ACCENT : XlsTheme.TEXT);
                    String text = Integer.toString(row + 1);
                    int x = Math.max(4, getWidth() - 6 - metrics.stringWidth(text));
                    int baseline = y + (height - metrics.getHeight()) / 2 + metrics.getAscent();
                    g.drawString(text, x, baseline);
                }
                y += height;
            }
            g.setColor(XlsTheme.BORDER);
            g.drawLine(getWidth() - 1, 0, getWidth() - 1, getHeight() - 1);
        } finally {
            g.dispose();
        }
    }
}
