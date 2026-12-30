package com.csuftt.xlseditor;

import javax.swing.SwingConstants;
import java.awt.Color;
import java.awt.Font;

/** Immutable painting metadata for one Excel cell. */
public record CellStyleData(
        String fontName,
        int fontSizePt,
        boolean bold,
        boolean italic,
        boolean underline,
        boolean strikeout,
        Color foreground,
        Color background,
        int horizontalAlignment,
        int verticalAlignment,
        boolean wrapText,
        Borders borders,
        String numberFormat
) {
    public record BorderSide(int width, Color color) {
        public static BorderSide none() {
            return new BorderSide(0, null);
        }
    }

    public record Borders(BorderSide top, BorderSide left, BorderSide bottom, BorderSide right) {
        public static Borders none() {
            return new Borders(BorderSide.none(), BorderSide.none(), BorderSide.none(), BorderSide.none());
        }
    }

    public Font toFont() {
        return buildFont(fontName);
    }

    /** Picks a font that can display the supplied CJK/mixed text. */
    public Font toFont(String text) {
        Font preferred = toFont();
        if (text == null || text.isEmpty() || preferred.canDisplayUpTo(text) == -1) {
            return preferred;
        }
        for (String family : new String[]{"Microsoft YaHei UI", "Microsoft YaHei", "SimSun", "Dialog"}) {
            Font candidate = buildFont(family);
            if (candidate.canDisplayUpTo(text) == -1) return candidate;
        }
        return buildFont("Dialog");
    }

    private Font buildFont(String family) {
        int style = Font.PLAIN;
        if (bold) style |= Font.BOLD;
        if (italic) style |= Font.ITALIC;
        int sizePx = Math.max(8, Math.round(fontSizePt * 96f / 72f));
        return new Font(family == null || family.isBlank() ? "Dialog" : family, style, sizePx);
    }

    public static CellStyleData defaultStyle() {
        return new CellStyleData(
                "Dialog", 11, false, false, false, false,
                Color.BLACK, null, SwingConstants.LEADING, SwingConstants.CENTER,
                false, Borders.none(), "General"
        );
    }
}
