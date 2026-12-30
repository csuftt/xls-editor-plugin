package com.csuftt.xlseditor;

import javax.swing.Icon;
import java.awt.Color;
import java.awt.Component;
import java.awt.Graphics;

/** Small monitor outline icon for the current-window fullscreen action. */
final class FullscreenIcon implements Icon {
    private static final Color COLOR = new Color(0x42, 0x73, 0x5B);
    private static final int SIZE = 20;

    @Override public void paintIcon(Component component, Graphics graphics, int x, int y) {
        Graphics g = graphics.create();
        try {
            g.setColor(COLOR);
            g.drawRoundRect(x + 2, y + 2, 15, 11, 2, 2);
            g.drawLine(x + 7, y + 16, x + 12, y + 16);
            g.drawLine(x + 9, y + 13, x + 9, y + 16);
            g.drawLine(x + 10, y + 13, x + 10, y + 16);
            g.drawLine(x + 5, y + 5, x + 8, y + 5);
            g.drawLine(x + 5, y + 5, x + 5, y + 8);
            g.drawLine(x + 14, y + 10, x + 11, y + 10);
            g.drawLine(x + 14, y + 10, x + 14, y + 7);
        } finally {
            g.dispose();
        }
    }

    @Override public int getIconWidth() { return SIZE; }
    @Override public int getIconHeight() { return SIZE; }
}
