package com.csuftt.xlseditor;

import javax.swing.JComponent;
import javax.swing.JTable;
import javax.swing.SwingConstants;
import javax.swing.table.TableCellRenderer;
import java.awt.Color;
import java.awt.Font;
import java.awt.FontMetrics;
import java.awt.Graphics;
import java.awt.Graphics2D;
import java.awt.Shape;
import java.util.ArrayList;
import java.util.List;

/** Paints Excel-like fills, fonts, alignment, wrapping, borders and merged-cell blanks. */
public final class ExcelCellRenderer extends JComponent implements TableCellRenderer {
    private static final int PAD_X = 4;
    private static final int PAD_Y = 2;

    private CellValue value = CellValue.empty();
    private CellStyleData style = CellStyleData.defaultStyle();
    private boolean selected;
    private boolean covered;
    private boolean deferTextForOverflow;

    @Override
    public java.awt.Component getTableCellRendererComponent(JTable table, Object value,
                                                             boolean isSelected, boolean hasFocus,
                                                             int row, int column) {
        this.value = value instanceof CellValue cellValue
                ? cellValue
                : CellValue.of(CellValue.Kind.TEXT, value == null ? "" : value.toString());
        // 整行/整列选区由表格统一绘制遮罩与绿色外框，避免每格绿框
        this.selected = isSelected
                && !(table instanceof MergedCellTable mergedTable && mergedTable.axisSelection() != null);
        SheetTableModel model = (SheetTableModel) table.getModel();
        WorkbookService.MergedRange range = model.mergedRangeAt(row, column);
        this.covered = range != null && !range.isAnchor(row, column);
        this.style = model.styleAt(row, column);
        this.deferTextForOverflow = !covered && table instanceof MergedCellTable mergedTable
                && mergedTable.overflowAvailableWidth(row, column) > 0;
        return this;
    }

    @Override
    protected void paintComponent(Graphics graphics) {
        if (covered) return;
        Graphics2D g = (Graphics2D) graphics.create();
        try {
            int width = getWidth();
            int height = getHeight();
            Color background = style.background() == null ? XlsTheme.SURFACE : style.background();
            g.setColor(background);
            g.fillRect(0, 0, width, height);
            paintBorders(g, width, height);
            if (selected) paintSelectionOutline(g, width, height);
            if (deferTextForOverflow) return;

            String text = value.displayText();
            if (text == null || text.isEmpty()) return;
            Font font = style.toFont(text);
            g.setFont(font);
            g.setColor(style.foreground());
            FontMetrics metrics = g.getFontMetrics();
            int availableWidth = Math.max(1, width - PAD_X * 2);
            int availableHeight = Math.max(1, height - PAD_Y * 2);
            List<String> lines = style.wrapText()
                    ? wrapLines(text, metrics, availableWidth)
                    : splitLines(text);
            int lineHeight = metrics.getHeight();
            int totalHeight = lines.size() * lineHeight;
            int baseline;
            if (style.verticalAlignment() == SwingConstants.TOP) {
                baseline = PAD_Y + metrics.getAscent();
            } else if (style.verticalAlignment() == SwingConstants.BOTTOM) {
                baseline = height - PAD_Y - totalHeight + metrics.getAscent();
            } else {
                baseline = PAD_Y + Math.max(0, (availableHeight - totalHeight) / 2) + metrics.getAscent();
            }
            Shape oldClip = g.getClip();
            g.clipRect(PAD_X, PAD_Y, availableWidth, availableHeight);
            for (String line : lines) {
                int lineWidth = metrics.stringWidth(line);
                int x;
                if (style.horizontalAlignment() == SwingConstants.CENTER) {
                    x = PAD_X + Math.max(0, (availableWidth - lineWidth) / 2);
                } else if (style.horizontalAlignment() == SwingConstants.RIGHT) {
                    x = PAD_X + Math.max(0, availableWidth - lineWidth);
                } else {
                    x = PAD_X;
                }
                g.drawString(line, x, baseline);
                baseline += lineHeight;
                if (baseline - metrics.getAscent() > height) break;
            }
            g.setClip(oldClip);
        } finally {
            g.dispose();
        }
    }

    private static void paintSelectionOutline(Graphics2D g, int width, int height) {
        g.setColor(XlsTheme.ACCENT);
        g.fillRect(0, 0, width, 2);
        g.fillRect(0, Math.max(0, height - 2), width, 2);
        g.fillRect(0, 0, 2, height);
        g.fillRect(Math.max(0, width - 2), 0, 2, height);
    }

    private void paintBorders(Graphics2D g, int width, int height) {
        CellStyleData.Borders borders = style.borders();
        drawBorderSide(g, borders.top(), 0, 0, width, true, true);
        drawBorderSide(g, borders.bottom(), 0, height - 1, width, true, false);
        drawBorderSide(g, borders.left(), 0, 0, height, false, true);
        drawBorderSide(g, borders.right(), width - 1, 0, height, false, false);
    }

    private void drawBorderSide(Graphics2D g, CellStyleData.BorderSide side,
                                int x, int y, int length, boolean horizontal, boolean topOrLeft) {
        int lineWidth = side.width() > 0 ? side.width() : 1;
        Color color = side.color() == null ? XlsTheme.GRID : side.color();
        g.setColor(color);
        for (int offset = 0; offset < lineWidth; offset++) {
            if (horizontal) {
                int yy = topOrLeft ? y + offset : y - offset;
                g.drawLine(x, yy, x + length - 1, yy);
            } else {
                int xx = topOrLeft ? x + offset : x - offset;
                g.drawLine(xx, y, xx, y + length - 1);
            }
        }
    }

    private static List<String> splitLines(String text) {
        List<String> lines = new ArrayList<>();
        int start = 0;
        for (int i = 0; i < text.length(); i++) {
            char ch = text.charAt(i);
            if (ch == '\n') {
                lines.add(stripCr(text.substring(start, i)));
                start = i + 1;
            }
        }
        lines.add(stripCr(text.substring(start)));
        return lines;
    }

    private static String stripCr(String value) {
        return value.endsWith("\r") ? value.substring(0, value.length() - 1) : value;
    }

    private static List<String> wrapLines(String text, FontMetrics metrics, int maxWidth) {
        List<String> result = new ArrayList<>();
        for (String paragraph : splitLines(text)) {
            if (paragraph.isEmpty()) {
                result.add("");
                continue;
            }
            StringBuilder line = new StringBuilder();
            for (int i = 0; i < paragraph.length(); i++) {
                char ch = paragraph.charAt(i);
                String candidate = line.toString() + ch;
                if (line.length() > 0 && metrics.stringWidth(candidate) > maxWidth) {
                    int lastSpace = line.lastIndexOf(" ");
                    if (lastSpace > 0 && !isCjk(ch)) {
                        result.add(line.substring(0, lastSpace));
                        String remainder = line.substring(lastSpace + 1);
                        line.setLength(0);
                        line.append(remainder).append(ch);
                    } else {
                        result.add(line.toString());
                        line.setLength(0);
                        line.append(ch);
                    }
                } else {
                    line.append(ch);
                }
            }
            if (line.length() > 0 || paragraph.isEmpty()) result.add(line.toString());
        }
        return result;
    }

    private static boolean isCjk(char ch) {
        return Character.UnicodeScript.of(ch) == Character.UnicodeScript.HAN
                || ch >= 0x3000 && ch <= 0x9fff;
    }
}
