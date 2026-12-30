package com.csuftt.xlseditor;

import org.junit.jupiter.api.Test;
import static org.junit.jupiter.api.Assertions.*;

class ViewAnchorMathTest {
    @Test void insertBeforeViewportMovesAnchorButKeepsScreenPixel() {
        int oldAnchorRow = 120;
        int oldCellY = 2411;
        int oldViewY = 2404;
        int offset = oldCellY - oldViewY;
        int newAnchorRow = ViewAnchorMath.afterInsert(oldAnchorRow, 112, 3);
        int newCellY = (newAnchorRow - oldAnchorRow) * 20 + oldCellY;
        int intraCellOffset = oldViewY - oldCellY;
        int newViewY = ViewAnchorMath.viewOrigin(newCellY, intraCellOffset);
        assertEquals(oldCellY - oldViewY, newCellY - newViewY);
    }

    @Test void insertAfterViewportDoesNotMoveVisibleAnchor() {
        int row = 120;
        int coordinate = 2400;
        assertEquals(row, ViewAnchorMath.afterInsert(row, 150, 4));
        assertEquals(coordinate, ViewAnchorMath.viewOrigin(coordinate, 0));
    }

    @Test void deletionBeforeViewportPreservesFollowingAnchor() {
        assertEquals(117, ViewAnchorMath.afterDelete(120, 100, 3));
        assertEquals(100, ViewAnchorMath.afterDelete(101, 100, 3),
                "删除范围覆盖首屏锚点时落到第一个幸存位置");
        assertEquals(40, ViewAnchorMath.afterDelete(40, 100, 3));
    }

    @Test void oppositeAxisAndNegativeOffsetAreClamped() {
        assertEquals(121, ViewAnchorMath.afterInsert(120, 110, 1));
        assertEquals(0, ViewAnchorMath.viewOrigin(2, -8));
    }
}
