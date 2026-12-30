package com.csuftt.xlseditor;

import javax.swing.JLabel;
import javax.swing.UIManager;
import java.awt.Font;
import java.awt.FontMetrics;

/** 按实际字宽分行，Swing 的 HTML 自动换行无法可靠拆分连续路径和无空格长文本。 */
final class CellPreview {
    private CellPreview() {}

    static String tooltip(String value) {
        if (value == null || value.isEmpty()) return null;
        Font font = UIManager.getFont("ToolTip.font");
        FontMetrics metrics = new JLabel().getFontMetrics(font == null ? XlsTheme.UI_FONT : font);
        int maxWidth = 420;
        int maxLines = Math.max(3, Math.min(10, 210 / metrics.getHeight()));
        StringBuilder html = new StringBuilder("<html>");
        int lines = 1;
        int width = 0;
        for (int i = 0; i < value.length();) {
            int cp = value.codePointAt(i);
            i += Character.charCount(cp);
            boolean newline = cp == '\n' || cp == '\r';
            if (cp == '\r' && i < value.length() && value.charAt(i) == '\n') i++;
            if (cp == '\t') cp = ' ';
            int advance = Math.max(1, metrics.charWidth(cp));
            if (newline || width + advance > maxWidth) {
                if (++lines > maxLines) {
                    html.append("<br>… 在公式栏查看完整内容");
                    break;
                }
                html.append("<br>");
                width = 0;
                if (newline) continue;
            }
            switch (cp) {
                case '&' -> html.append("&amp;");
                case '<' -> html.append("&lt;");
                case '>' -> html.append("&gt;");
                default -> html.appendCodePoint(cp);
            }
            width += advance;
        }
        return html.append("</html>").toString();
    }
}
