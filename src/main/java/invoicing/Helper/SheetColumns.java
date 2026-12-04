package invoicing.Helper;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.CellValue;
import org.apache.poi.ss.usermodel.FormulaEvaluator;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;

import java.text.Normalizer;
import java.util.Locale;

/**
 * Reads the input files by column title instead of fixed positions, and reads formula cells by computing them.
 *
 * Input files do not always have the same columns (newer ones add "Segmento de Talento", "Tarifa Centro" and
 * "Facturación Centro"), and files exported by the invoicing system hold formulas without a saved result
 * (they show the right value in Excel, but a program reading the saved value gets nothing).
 */
public final class SheetColumns {

    private SheetColumns() {
    }

    /** Lower case, without accents and surrounding spaces: "Facturación Cliente" → "facturacion cliente". */
    public static String normalize(String value) {
        if (value == null) {
            return "";
        }
        return Normalizer.normalize(value, Normalizer.Form.NFD)
                .replaceAll("\\p{M}+", "")
                .trim()
                .toLowerCase(Locale.ROOT);
    }

    /** Column of the first cell of this row whose title is one of {@code titles}, or -1. */
    public static int find(Row row, String... titles) {
        if (row == null) {
            return -1;
        }
        for (Cell cell : row) {
            if (cell.getCellType() != CellType.STRING) {
                continue;
            }
            String name = normalize(cell.getStringCellValue());
            for (String title : titles) {
                if (name.equals(normalize(title))) {
                    return cell.getColumnIndex();
                }
            }
        }
        return -1;
    }

    /** Column of the first cell of the sheet (scanning row by row) whose title is one of {@code titles}, or {@code defaultColumn}. */
    public static int find(Sheet sheet, int defaultColumn, String... titles) {
        if (sheet == null) {
            return defaultColumn;
        }
        for (Row row : sheet) {
            int col = find(row, titles);
            if (col >= 0) {
                return col;
            }
        }
        return defaultColumn;
    }

    /**
     * Numeric value of a cell. A formula is computed (its saved result is used only when it cannot be computed);
     * text such as "14,01" is parsed. Anything else is 0.
     */
    public static double number(Cell cell, FormulaEvaluator evaluator) {
        if (cell == null) {
            return 0.0;
        }
        CellType type = cell.getCellType();
        if (type == CellType.FORMULA) {
            if (evaluator != null) {
                try {
                    CellValue value = evaluator.evaluate(cell);
                    if (value != null && value.getCellType() == CellType.NUMERIC) {
                        return value.getNumberValue();
                    }
                    if (value != null && value.getCellType() == CellType.STRING) {
                        return parse(value.getStringValue());
                    }
                    return 0.0;
                } catch (RuntimeException e) {
                    // Unsupported function: fall back to the saved result below.
                }
            }
            type = cell.getCachedFormulaResultType();
        }
        if (type == CellType.NUMERIC) {
            return cell.getNumericCellValue();
        }
        if (type == CellType.STRING) {
            return parse(cell.getStringCellValue());
        }
        return 0.0;
    }

    /** True when the cell holds a number, or a formula that computes to one. */
    public static boolean isNumber(Cell cell, FormulaEvaluator evaluator) {
        if (cell == null) {
            return false;
        }
        if (cell.getCellType() == CellType.NUMERIC) {
            return true;
        }
        if (cell.getCellType() != CellType.FORMULA) {
            return false;
        }
        if (evaluator != null) {
            try {
                CellValue value = evaluator.evaluate(cell);
                return value != null && value.getCellType() == CellType.NUMERIC;
            } catch (RuntimeException e) {
                // fall through to the saved result
            }
        }
        return cell.getCachedFormulaResultType() == CellType.NUMERIC;
    }

    private static double parse(String text) {
        String value = text == null ? "" : text.trim().replace(" ", "");
        if (value.isEmpty()) {
            return 0.0;
        }
        if (value.contains(",") && value.contains(".")) {
            value = value.replace(".", "");
        }
        try {
            return Double.parseDouble(value.replace(',', '.'));
        } catch (NumberFormatException e) {
            return 0.0;
        }
    }
}
