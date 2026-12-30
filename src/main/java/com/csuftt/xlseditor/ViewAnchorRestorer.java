package com.csuftt.xlseditor;

import java.awt.Point;
import java.awt.Rectangle;

/** 插删结构后更新零基视口锚点，同时保留单元格在屏幕内的像素位置。 */
final class ViewAnchorRestorer {
    record Snapshot(int viewX, int viewY, Rectangle viewportBounds) { }

    private ViewAnchorRestorer() { }

    static Snapshot capture(javax.swing.JViewport viewport) {
        Point position = viewport.getViewPosition();
        return new Snapshot(position.x, position.y, viewport.getBounds());
    }

    static void restoreNow(javax.swing.JViewport viewport, MergedCellTable view, int row, int column,
                           int offsetX, int offsetY) {
        if (row < 0 || column < 0 || row >= view.getRowCount() || column >= view.getColumnCount()) return;
        Rectangle anchor = view.getCellRect(row, column, true);
        int maxX = Math.max(0, view.getWidth() - viewport.getExtentSize().width);
        int maxY = Math.max(0, view.getHeight() - viewport.getExtentSize().height);
        viewport.setViewPosition(new Point(clamp(anchor.x + offsetX, maxX),
                clamp(anchor.y + offsetY, maxY)));
    }

    static int anchorAfterInsert(int anchor, int index, int count) {
        return anchor >= index ? Math.addExact(anchor, count) : anchor;
    }

    static int anchorAfterDelete(int anchor, int index, int count) {
        int end = Math.addExact(index, count);
        if (anchor < index) return anchor;
        if (anchor >= end) return anchor - count;
        return index;
    }

    static int viewOrigin(int anchorCoordinate, int intraAnchorOffset) {
        return Math.max(0, anchorCoordinate + intraAnchorOffset);
    }

    static int screenCoordinate(int anchorCoordinate, int intraAnchorOffset, int viewPosition) {
        return viewOrigin(anchorCoordinate, intraAnchorOffset) - viewPosition;
    }

    private static int clamp(int value, int max) {
        return Math.max(0, Math.min(value, max));
    }
}
