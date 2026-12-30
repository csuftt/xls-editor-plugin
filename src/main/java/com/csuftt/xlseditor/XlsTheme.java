package com.csuftt.xlseditor;

import javax.swing.AbstractButton;
import javax.swing.BorderFactory;
import javax.swing.JButton;
import javax.swing.JComponent;
import javax.swing.JScrollBar;
import javax.swing.JScrollPane;
import javax.swing.JTabbedPane;
import javax.swing.JTextArea;
import javax.swing.SwingConstants;
import javax.swing.border.EmptyBorder;
import javax.swing.border.LineBorder;
import javax.swing.plaf.basic.BasicButtonUI;
import javax.swing.plaf.basic.BasicScrollBarUI;
import javax.swing.plaf.basic.BasicTabbedPaneUI;
import java.awt.Color;
import java.awt.Dimension;
import java.awt.Font;
import java.awt.FontMetrics;
import java.awt.Graphics;
import java.awt.Insets;
import java.awt.Rectangle;

/** Fixed light workspace palette; workbook UI never follows the IDE dark theme. */
final class XlsTheme {
    static final Color SURFACE = Color.WHITE;
    static final Color CHROME = new Color(0xF5F6F7);
    static final Color HEADER_BACKGROUND = new Color(0xF2F3F4);
    static final Color BORDER = new Color(0xD9DCE0);
    static final Color GRID = new Color(0xD9D9D9);
    static final Color TEXT = new Color(0x222222);
    static final Color MUTED = new Color(0x666666);
    static final Color DISABLED = new Color(0x9A9EA4);
    static final Color HOVER = new Color(0xEAECEF);
    static final Color PRESSED = new Color(0xDDE1E5);
    static final Color ACCENT = new Color(0x1E8E4E);
    static final Color ACCENT_SOFT = new Color(0xE7F4EC);
    static final Color TEXT_SELECTION = new Color(0xD6EBDD);
    static final Color NOTICE_BACKGROUND = new Color(0xFFF8E1);
    static final Color NOTICE_FOREGROUND = new Color(0x7A5600);
    static final Color SCROLL_THUMB = new Color(0xC2C6CB);

    static final Font UI_FONT = new Font("Microsoft YaHei UI", Font.PLAIN, 12);
    static final Font UI_BOLD = UI_FONT.deriveFont(Font.BOLD);

    private XlsTheme() {}

    static void styleButton(AbstractButton button) {
        button.setUI(new LightButtonUI());
        button.setFont(UI_FONT);
        button.setForeground(TEXT);
        button.setBackground(SURFACE);
        button.setOpaque(true);
        button.setContentAreaFilled(true);
        button.setFocusPainted(false);
        button.setRolloverEnabled(true);
        button.setBorder(BorderFactory.createCompoundBorder(
                new LineBorder(BORDER, 1, true),
                new EmptyBorder(2, 9, 2, 9)));
    }

    static void styleScrollPane(JScrollPane pane) {
        pane.setBorder(BorderFactory.createEmptyBorder());
        pane.setBackground(SURFACE);
        pane.getViewport().setBackground(SURFACE);
        styleScrollBar(pane.getVerticalScrollBar());
        styleScrollBar(pane.getHorizontalScrollBar());
        pane.getVerticalScrollBar().setUnitIncrement(20);
        pane.getHorizontalScrollBar().setUnitIncrement(20);
    }

    static void styleTextArea(JTextArea area) {
        area.setFont(UI_FONT);
        area.setForeground(TEXT);
        area.setBackground(SURFACE);
        area.setCaretColor(TEXT);
        area.setSelectionColor(TEXT_SELECTION);
        area.setSelectedTextColor(TEXT);
        area.setBorder(new EmptyBorder(4, 5, 4, 5));
    }

    static void styleTabbedPane(JTabbedPane tabs) {
        tabs.setUI(new LightTabbedPaneUI());
        tabs.setFont(UI_FONT);
        tabs.setForeground(TEXT);
        tabs.setBackground(CHROME);
        tabs.setOpaque(true);
        tabs.setBorder(BorderFactory.createEmptyBorder());
    }

    static void styleContentOnlyTabbedPane(JTabbedPane tabs) {
        tabs.setUI(new ContentOnlyTabbedPaneUI());
        tabs.setFont(UI_FONT);
        tabs.setForeground(TEXT);
        tabs.setBackground(CHROME);
        tabs.setOpaque(true);
        tabs.setBorder(BorderFactory.createEmptyBorder());
    }

    private static void styleScrollBar(JScrollBar bar) {
        bar.setUI(new BasicScrollBarUI() {
            @Override protected void configureScrollBarColors() {
                thumbColor = SCROLL_THUMB;
                trackColor = CHROME;
            }

            @Override protected JButton createDecreaseButton(int orientation) {
                return zeroButton();
            }

            @Override protected JButton createIncreaseButton(int orientation) {
                return zeroButton();
            }

            @Override protected void paintTrack(Graphics g, JComponent c, Rectangle r) {
                g.setColor(CHROME);
                g.fillRect(r.x, r.y, r.width, r.height);
            }

            @Override protected void paintThumb(Graphics g, JComponent c, Rectangle r) {
                if (r.width <= 0 || r.height <= 0) return;
                g.setColor(SCROLL_THUMB);
                g.fillRect(r.x + 2, r.y + 2, Math.max(1, r.width - 4), Math.max(1, r.height - 4));
            }
        });
        bar.setOpaque(true);
        bar.setBackground(CHROME);
        bar.setBorder(null);
    }

    private static JButton zeroButton() {
        JButton button = new JButton();
        button.setPreferredSize(new Dimension(0, 0));
        button.setMinimumSize(new Dimension(0, 0));
        button.setMaximumSize(new Dimension(0, 0));
        button.setFocusable(false);
        button.setBorder(null);
        button.setBackground(SURFACE);
        button.setOpaque(false);
        button.setContentAreaFilled(false);
        return button;
    }

    private static final class LightButtonUI extends BasicButtonUI {
        @Override public void paint(Graphics g, JComponent c) {
            AbstractButton button = (AbstractButton) c;
            if (button.isOpaque()) {
                Color fill = button.getModel().isPressed()
                        ? PRESSED
                        : (button.getModel().isRollover() ? HOVER
                        : (button.isSelected() ? ACCENT_SOFT : SURFACE));
                g.setColor(fill);
                g.fillRect(0, 0, button.getWidth(), button.getHeight());
            }
            super.paint(g, c);
        }

        @Override protected void paintButtonPressed(Graphics g, AbstractButton button) {
            if (button.isOpaque()) {
                g.setColor(PRESSED);
                g.fillRect(0, 0, button.getWidth(), button.getHeight());
            }
        }

        @Override protected void paintText(Graphics g, AbstractButton button,
                                           Rectangle textRect, String text) {
            g.setFont(button.getFont());
            g.setColor(button.isEnabled() ? button.getForeground() : DISABLED);
            FontMetrics metrics = g.getFontMetrics();
            g.drawString(text, textRect.x, textRect.y + metrics.getAscent());
        }
    }

    private static final class ContentOnlyTabbedPaneUI extends BasicTabbedPaneUI {
        @Override protected void installDefaults() {
            super.installDefaults();
            tabAreaInsets = new Insets(0, 0, 0, 0);
            selectedTabPadInsets = new Insets(0, 0, 0, 0);
            contentBorderInsets = new Insets(0, 0, 0, 0);
        }

        @Override protected int calculateTabAreaHeight(int tabPlacement, int horizRunCount, int maxTabHeight) {
            return 0;
        }

        @Override protected int calculateTabAreaWidth(int tabPlacement, int vertRunCount, int maxTabHeight) {
            return 0;
        }

        @Override protected void paintTabArea(Graphics g, int tabPlacement, int selectedIndex) {
            // 可视 Sheet 标签由 SheetTabBar 绘制，这里只承载内容区域。
        }

        @Override protected void paintContentBorder(Graphics g, int tabPlacement, int selectedIndex) {
        }
    }

    private static final class LightTabbedPaneUI extends BasicTabbedPaneUI {
        @Override protected void installDefaults() {
            super.installDefaults();
            tabInsets = new Insets(4, 14, 4, 14);
            selectedTabPadInsets = new Insets(0, 0, 0, 0);
            tabAreaInsets = new Insets(0, 0, 0, 0);
            contentBorderInsets = new Insets(0, 0, 0, 0);
        }

        @Override public void paint(Graphics g, JComponent c) {
            g.setColor(CHROME);
            g.fillRect(0, 0, c.getWidth(), c.getHeight());
            super.paint(g, c);
        }

        @Override protected int calculateTabHeight(int tabPlacement, int tabIndex, int fontHeight) {
            return 29;
        }

        @Override protected void paintTabBackground(Graphics g, int tabPlacement, int tabIndex,
                                                    int x, int y, int w, int h, boolean isSelected) {
            g.setColor(isSelected ? SURFACE : CHROME);
            g.fillRect(x, y, w, h);
        }

        @Override protected void paintTabBorder(Graphics g, int tabPlacement, int tabIndex,
                                                int x, int y, int w, int h, boolean isSelected) {
            g.setColor(BORDER);
            g.drawLine(x, y + h - 1, x + w, y + h - 1);
            if (isSelected) {
                g.setColor(ACCENT);
                g.fillRect(x, y + h - 2, w, 2);
            }
        }

        @Override protected void paintContentBorder(Graphics g, int tabPlacement, int selectedIndex) {
            // The styled scroll pane supplies its own light separator.
        }

        @Override protected void paintFocusIndicator(Graphics g, int tabPlacement,
                                                     Rectangle[] rects, int tabIndex,
                                                     Rectangle iconRect, Rectangle textRect,
                                                     boolean isSelected) {
        }
    }
}
