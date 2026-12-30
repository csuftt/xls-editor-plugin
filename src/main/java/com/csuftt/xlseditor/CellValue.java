package com.csuftt.xlseditor;

import java.util.Objects;

/** A cell's displayed text, editable raw text, source type and formula. */
public final class CellValue {
    public enum Kind { EMPTY, TEXT, NUMBER, BOOLEAN, DATE, FORMULA, ERROR }

    private final Kind kind;
    private final String displayText;
    private final String editText;
    private final String formula;
    private final String rawValue;
    private final String numberFormat;

    private CellValue(Kind kind, String displayText, String editText,
                      String formula, String rawValue, String numberFormat) {
        this.kind = kind == null ? Kind.EMPTY : kind;
        this.displayText = displayText == null ? "" : displayText;
        this.editText = editText == null ? "" : editText;
        this.formula = formula;
        this.rawValue = rawValue == null ? "" : rawValue;
        this.numberFormat = numberFormat == null ? "" : numberFormat;
    }

    public static CellValue empty() {
        return new CellValue(Kind.EMPTY, "", "", null, "", "");
    }

    /** Compatibility factory used for values whose display and edit text match. */
    public static CellValue of(Kind kind, String text) {
        return new CellValue(kind, text, text, null, text, "");
    }

    public static CellValue of(Kind kind, String displayText, String editText) {
        return new CellValue(kind, displayText, editText, null, editText, "");
    }

    public static CellValue formula(String formula, String displayText, String rawValue, String numberFormat) {
        String normalized = formula == null ? "" : formula;
        return new CellValue(Kind.FORMULA, displayText, "=" + normalized,
                normalized, rawValue, numberFormat);
    }

    public static CellValue typed(Kind kind, String displayText, String editText,
                                  String formula, String rawValue, String numberFormat) {
        return new CellValue(kind, displayText, editText, formula, rawValue, numberFormat);
    }

    public Kind kind() { return kind; }
    public String displayText() { return displayText; }
    public String editText() { return editText; }
    /** Formula without a leading '='; null for non-formula cells. */
    public String formula() { return formula; }
    /** Exact raw value used to restore an undo snapshot without reparsing. */
    public String rawValue() { return rawValue; }
    public String numberFormat() { return numberFormat; }

    /** Backwards-compatible alias for the value displayed in the grid. */
    public String text() { return displayText; }

    @Override public String toString() { return editText; }

    @Override public boolean equals(Object o) {
        if (!(o instanceof CellValue other)) return false;
        return kind == other.kind
                && Objects.equals(displayText, other.displayText)
                && Objects.equals(editText, other.editText)
                && Objects.equals(formula, other.formula)
                && Objects.equals(rawValue, other.rawValue)
                && Objects.equals(numberFormat, other.numberFormat);
    }

    @Override public int hashCode() {
        return Objects.hash(kind, displayText, editText, formula, rawValue, numberFormat);
    }
}
