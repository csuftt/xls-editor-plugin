package com.csuftt.xlseditor;

import org.junit.jupiter.api.Test;

import javax.swing.JToolTip;
import javax.swing.SwingUtilities;
import java.awt.Dimension;

import static org.junit.jupiter.api.Assertions.*;

class CellPreviewTest {
    @Test void longTextHasBoundedRenderedSize() throws Exception {
        SwingUtilities.invokeAndWait(() -> {
            for (String text : new String[]{"没有空格的中文内容".repeat(500), "W".repeat(8000),
                    "/data/backup/storage/".repeat(300), "第一段\r\n第二段\n".repeat(600)}) {
                JToolTip tip = new JToolTip();
                String preview = CellPreview.tooltip(text);
                assertTrue(preview.contains("<br>"));
                assertTrue(preview.contains("公式栏"));
                tip.setTipText(preview);
                Dimension size = tip.getPreferredSize();
                assertTrue(size.width < 520 && size.height < 300, size.toString());
                assertTrue(size.height > 30);
            }
            assertEquals("<html>&lt;tag&gt;&amp;<br>原文</html>", CellPreview.tooltip("<tag>&\r\n原文"));
        });
    }
}
