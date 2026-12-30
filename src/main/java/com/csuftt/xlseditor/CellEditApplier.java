package com.csuftt.xlseditor;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DateUtil;

import java.math.BigDecimal;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.time.format.DateTimeParseException;
import java.util.List;
import java.util.Locale;

/** Converts user input into a POI cell value while preserving the cell style. */
public final class CellEditApplier {
    private static final List<DateTimeFormatter> DATE_TIME_FORMATS = List.of(
            formatter("yyyy-MM-dd HH:mm:ss"),
            formatter("yyyy-MM-dd HH:mm"),
            formatter("yyyy/M/d H:mm:ss"),
            formatter("yyyy/M/d H:mm"),
            formatter("yyyy/MM/dd HH:mm:ss"),
            formatter("yyyy/MM/dd HH:mm"),
            formatter("yyyy年M月d日 H:mm:ss"),
            formatter("yyyy年M月d日 H:mm")
    );
    private static final List<DateTimeFormatter> DATE_FORMATS = List.of(
            formatter("yyyy-MM-dd"),
            formatter("yyyy-M-d"),
            formatter("yyyy/M/d"),
            formatter("yyyy/MM/dd"),
            formatter("yyyy年M月d日")
    );

    private CellEditApplier() {}

    private static DateTimeFormatter formatter(String pattern) {
        return DateTimeFormatter.ofPattern(pattern, Locale.ROOT);
    }

    public static void apply(Cell cell, String input) {
        String value = input == null ? "" : input;
        if (value.isEmpty()) {
            cell.setBlank();
            return;
        }
        if (value.startsWith("=")) {
            String formula = value.substring(1).trim();
            if (formula.isEmpty()) {
                throw new IllegalArgumentException("公式不能为空");
            }
            try {
                cell.setBlank();
                cell.setCellFormula(formula);
            } catch (RuntimeException ex) {
                throw new IllegalArgumentException("公式格式错误: " + ex.getMessage(), ex);
            }
            return;
        }

        String trimmed = value.trim();
        CellStyle style = cell.getCellStyle();
        String format = style == null ? "General" : style.getDataFormatString();
        boolean textFormat = "@".equals(format);
        boolean dateFormat = style != null
                && DateUtil.isADateFormat(style.getDataFormat(), format);

        if (!textFormat && dateFormat) {
            LocalDateTime dateTime = parseDate(trimmed);
            if (dateTime != null) {
                cell.setBlank();
                cell.setCellValue(dateTime);
                return;
            }
        }
        if (!textFormat && ("true".equalsIgnoreCase(trimmed) || "false".equalsIgnoreCase(trimmed))) {
            cell.setBlank();
            cell.setCellValue(Boolean.parseBoolean(trimmed));
            return;
        }
        if (!textFormat && looksLikeNumber(trimmed)) {
            try {
                double number = new BigDecimal(trimmed).doubleValue();
                cell.setBlank();
                cell.setCellValue(number);
                return;
            } catch (NumberFormatException ignored) {
                // Fall through to text so values outside Excel's numeric range are not lost silently.
            }
        }
        // Clearing first avoids POI leaving a stale <is> from an existing inlineStr cell.
        cell.setBlank();
        // Keep the unmodified input so leading/trailing spaces in text are not lost.
        cell.setCellValue(value);
    }

    private static boolean looksLikeNumber(String value) {
        if (value.isEmpty()) return false;
        return value.matches("[+-]?(?:\\d+(?:\\.\\d*)?|\\.\\d+)(?:[eE][+-]?\\d+)?");
    }

    private static LocalDateTime parseDate(String text) {
        if (text.isEmpty()) return null;
        for (DateTimeFormatter formatter : DATE_TIME_FORMATS) {
            try {
                return LocalDateTime.parse(text, formatter);
            } catch (DateTimeParseException ignored) {
                // Try the next supported pattern.
            }
        }
        for (DateTimeFormatter formatter : DATE_FORMATS) {
            try {
                return LocalDate.parse(text, formatter).atStartOfDay();
            } catch (DateTimeParseException ignored) {
                // Try the next supported pattern.
            }
        }
        return null;
    }

    public static CellType typeFor(String input) {
        String value = input == null ? "" : input;
        if (value.isEmpty()) return CellType.BLANK;
        if (value.startsWith("=")) return CellType.FORMULA;
        String trimmed = value.trim();
        if ("true".equalsIgnoreCase(trimmed) || "false".equalsIgnoreCase(trimmed)) return CellType.BOOLEAN;
        if (looksLikeNumber(trimmed)) return CellType.NUMERIC;
        return CellType.STRING;
    }
}
