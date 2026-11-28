package invoicing.service.rate;

import invoicing.Helper.ReferenceData;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.Row;

import java.math.BigDecimal;
import java.math.RoundingMode;
import java.text.Normalizer;
import java.util.Locale;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * Turns one row of a "Facturación" sheet into a (rate, hours) pair.
 *
 * Columns used (by default; the real positions are read from each "Número Empleado" header row):
 * A = Número Empleado, B = name/label, C = Tipo, D = Cantidad (hours),
 * G = Tarifa Cliente, H = Facturación Cliente (amount).
 *
 * Rules:
 * - Rows whose column A is a "Número Empleado" header, or where A and B are both empty, are skipped.
 * - G = 0: tool/expense line, rate = 1 EUR and hours = H.
 * - G equals the number just before "EUR" in C: rate = G and hours = D.
 * - Otherwise, if B contains a rate (e.g. "(14.01€)", "(25.43 Euro)"): rate = that value and hours = H / rate.
 * - Otherwise, if C contains a rate (e.g. "Hora Extra: Tarifa 14,01 EUR > Normal"): rate = that value and
 *   hours = H / rate (the base rate of extra-hours lines whose B has no rate).
 * - Otherwise: rate = G and hours = D.
 */
public class InputRowProcessor {

    public static final BigDecimal TOOLS_RATE = BigDecimal.ONE.setScale(2, RoundingMode.HALF_UP);

    private static final Pattern RATE_BEFORE_EUR = Pattern.compile("([0-9]+(?:[.,][0-9]+)?)\\s*EUR");
    private static final Pattern RATE_IN_LABEL = Pattern.compile("([0-9]+(?:[.,][0-9]+)?)\\s*(?:€|EUR|Euros?)",
            Pattern.CASE_INSENSITIVE);
    private static final BigDecimal RATE_TOLERANCE = new BigDecimal("0.005");

    // Default positions (A, B, C, D, G, H); updated from each "Número Empleado" header row,
    // because some files have an extra column (e.g. "Segmento de Talento") before "Tipo".
    private static final int DEFAULT_TIPO = 2;
    private static final int DEFAULT_CANTIDAD = 3;
    private static final int DEFAULT_TARIFA_CLIENTE = 6;
    private static final int DEFAULT_FACTURACION_CLIENTE = 7;

    private final DataFormatter formatter = new DataFormatter(Locale.US);

    private int tipoCol = DEFAULT_TIPO;
    private int cantidadCol = DEFAULT_CANTIDAD;
    private int tarifaClienteCol = DEFAULT_TARIFA_CLIENTE;
    private int facturacionClienteCol = DEFAULT_FACTURACION_CLIENTE;

    /** Call before reading a new sheet so column positions start from the defaults. */
    public void resetColumns() {
        tipoCol = DEFAULT_TIPO;
        cantidadCol = DEFAULT_CANTIDAD;
        tarifaClienteCol = DEFAULT_TARIFA_CLIENTE;
        facturacionClienteCol = DEFAULT_FACTURACION_CLIENTE;
    }

    private void readHeader(Row row) {
        for (Cell cell : row) {
            String name = normalize(text(cell));
            int col = cell.getColumnIndex();
            if (name.equals("tipo")) {
                tipoCol = col;
            } else if (name.equals("cantidad")) {
                cantidadCol = col;
            } else if (name.equals("tarifa cliente")) {
                tarifaClienteCol = col;
            } else if (name.equals("facturacion cliente")) {
                facturacionClienteCol = col;
            }
        }
    }

    /** One usable source row: the rate it is grouped under and the hours it contributes. */
    public static final class RateLine {
        private final BigDecimal rate;
        private final double hours;
        private final boolean tool;
        private final String employeeNumber;
        private final String label;
        private String groupId = "";

        RateLine(BigDecimal rate, double hours, boolean tool, String employeeNumber, String label) {
            this.rate = rate.setScale(2, RoundingMode.HALF_UP);
            this.hours = hours;
            this.tool = tool;
            this.employeeNumber = ReferenceData.normalizeEmployeeNumber(employeeNumber);
            this.label = label == null ? "" : label.trim();
        }

        /** Employee number from column A; empty for adjustment and expense lines. */
        public String getEmployeeNumber() {
            return employeeNumber;
        }

        /** Column B: the employee name, or the adjustment/expense description. */
        public String getLabel() {
            return label;
        }

        /** Group ID assigned by {@link GroupAssigner}; empty when unknown. */
        public String getGroupId() {
            return groupId;
        }

        void setGroupId(String groupId) {
            this.groupId = groupId == null ? "" : groupId;
        }

        public BigDecimal getRate() {
            return rate;
        }

        public double getHours() {
            return hours;
        }

        /** Rate × hours: what this line adds to the Facturacion EUR column of the report. */
        public double getAmount() {
            return rate.doubleValue() * hours;
        }

        public boolean isTool() {
            return tool;
        }
    }

    /** Returns the rate line for this row, or null when the row must be skipped. */
    public RateLine processRow(Row row) {
        if (row == null) {
            return null;
        }

        Cell cellA = row.getCell(0);
        // Numeric employee numbers are read as whole numbers, whatever their display format ("213,407").
        String colA = cellA != null && cellA.getCellType() == CellType.NUMERIC
                ? String.valueOf((long) cellA.getNumericCellValue())
                : text(cellA);
        String colB = text(row.getCell(1));
        if (isEmployeeHeader(colA)) {
            readHeader(row);
            return null;
        }
        if (colA.isEmpty() && colB.isEmpty()) {
            return null;
        }

        String colC = text(row.getCell(tipoCol));
        double colD = number(row.getCell(cantidadCol));
        BigDecimal colG = BigDecimal.valueOf(number(row.getCell(tarifaClienteCol)));
        double colH = number(row.getCell(facturacionClienteCol));

        if (colG.compareTo(BigDecimal.ZERO) == 0) {
            return new RateLine(TOOLS_RATE, colH, true, colA, colB);
        }

        BigDecimal rateInC = firstRate(RATE_BEFORE_EUR, colC);
        if (rateInC != null && sameRate(colG, rateInC)) {
            return new RateLine(colG, colD, false, colA, colB);
        }

        BigDecimal rateInB = firstRate(RATE_IN_LABEL, colB);
        if (rateInB != null && rateInB.compareTo(BigDecimal.ZERO) > 0) {
            double hours = colH / rateInB.doubleValue();
            return new RateLine(rateInB, hours, false, colA, colB);
        }

        if (rateInC != null && rateInC.compareTo(BigDecimal.ZERO) > 0) {
            double hours = colH / rateInC.doubleValue();
            return new RateLine(rateInC, hours, false, colA, colB);
        }

        return new RateLine(colG, colD, false, colA, colB);
    }

    private static boolean isEmployeeHeader(String colA) {
        if (colA.isEmpty()) {
            return false;
        }
        return normalize(colA).startsWith("numero empleado");
    }

    private static String normalize(String value) {
        return Normalizer.normalize(value, Normalizer.Form.NFD)
                .replaceAll("\\p{M}+", "")
                .trim()
                .toLowerCase(Locale.ROOT);
    }

    private static boolean sameRate(BigDecimal a, BigDecimal b) {
        return a.subtract(b).abs().compareTo(RATE_TOLERANCE) <= 0;
    }

    private static BigDecimal firstRate(Pattern pattern, String text) {
        if (text == null || text.isEmpty()) {
            return null;
        }
        Matcher matcher = pattern.matcher(text);
        if (!matcher.find()) {
            return null;
        }
        try {
            return new BigDecimal(matcher.group(1).replace(',', '.'));
        } catch (NumberFormatException e) {
            return null;
        }
    }

    private String text(Cell cell) {
        if (cell == null) {
            return "";
        }
        if (cell.getCellType() == CellType.FORMULA) {
            CellType cached = cell.getCachedFormulaResultType();
            if (cached == CellType.STRING) {
                return cell.getStringCellValue().trim();
            }
            if (cached == CellType.NUMERIC) {
                return formatter.formatRawCellContents(cell.getNumericCellValue(), -1, "General").trim();
            }
            return "";
        }
        return formatter.formatCellValue(cell).trim();
    }

    /** Numeric value of a cell (formulas use their cached result); text such as "14,01" is parsed too. */
    private static double number(Cell cell) {
        if (cell == null) {
            return 0.0;
        }
        CellType type = cell.getCellType() == CellType.FORMULA ? cell.getCachedFormulaResultType() : cell.getCellType();
        if (type == CellType.NUMERIC) {
            return cell.getNumericCellValue();
        }
        if (type == CellType.STRING) {
            String value = cell.getStringCellValue().trim().replace(" ", "");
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
        return 0.0;
    }
}
