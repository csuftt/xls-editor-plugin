package com.csuftt.xlseditor;

/** 插删结构后更新零基锚点，同时保留其相对视口的像素偏移。 */
final class ViewAnchorMath {
    private ViewAnchorMath() { }

    static int afterInsert(int anchor, int index, int count) {
        return anchor >= index ? Math.addExact(anchor, count) : anchor;
    }

    static int afterDelete(int anchor, int index, int count) {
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
}
