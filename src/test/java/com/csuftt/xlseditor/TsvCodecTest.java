package com.csuftt.xlseditor;

import org.junit.jupiter.api.Test;

import java.util.List;

import static org.junit.jupiter.api.Assertions.*;

class TsvCodecTest {
    @Test
    void encodesAndDecodesChineseTabsNewlinesAndQuotes() {
        List<List<String>> rows = List.of(
                List.of("中文", "带\t制表符", "带\n换行"),
                List.of("引号\"内容", "", "=SUM(A1:A2)")
        );
        String encoded = TsvCodec.encode(rows);
        assertEquals(rows, TsvCodec.decode(encoded));
    }
}
