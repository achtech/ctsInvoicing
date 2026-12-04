package invoicing.service.ext;

import invoicing.Helper.SheetColumns;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.FormulaEvaluator;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.File;
import java.io.FileInputStream;
import java.text.Normalizer;
import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;

public class ExcelReader {

    /** Column of "Facturación Cliente" in files without the "Segmento de Talento" / "Tarifa Centro" columns (H). */
    private static final int DEFAULT_COST_COL = 7;

    public static class ServiceTeamRaw {
        private String label;
        private Double cost;
        private CellStyle style;
        /** Employees of this service team block: employee number (column A) -> name (column B). */
        private final Map<String, String> employees;

        public ServiceTeamRaw(String label, Double cost, CellStyle style) {
            this(label, cost, style, new LinkedHashMap<>());
        }

        public ServiceTeamRaw(String label, Double cost, CellStyle style, Map<String, String> employees) {
            this.label = label;
            this.cost = cost;
            this.style = style;
            this.employees = employees == null ? new LinkedHashMap<>() : employees;
        }

        public Map<String, String> getEmployees() {
            return employees;
        }

        public String getLabel() {
            return label;
        }

        public Double getCost() {
            return cost;
        }

        public CellStyle getStyle() {
            return style;
        }
    }

    public List<ServiceTeamRaw> extractRawServiceTeams(File file) throws Exception {
        return extractRawServiceTeams(file, null);
    }

    public List<ServiceTeamRaw> extractRawServiceTeams(File file, String monthSpanish) throws Exception {
        List<ServiceTeamRaw> result = new ArrayList<>();
        try (FileInputStream fis = new FileInputStream(file);
             Workbook wb = new XSSFWorkbook(fis)) {

            Sheet sheet = findSheet(wb, monthSpanish, monthSpanish == null || monthSpanish.isBlank());
            if (sheet == null) {
                return result;
            }

            FormulaEvaluator evaluator = wb.getCreationHelper().createFormulaEvaluator();

            String currentLabel = null;
            int costCol = DEFAULT_COST_COL;
            Double lastCost = null;
            CellStyle lastStyle = null;
            Map<String, String> employees = new LinkedHashMap<>();
            DataFormatter formatter = new DataFormatter(Locale.US);

            for (int i = 0; i <= sheet.getLastRowNum(); i++) {
                Row row = sheet.getRow(i);
                if (row == null) continue;

                Cell b = row.getCell(1);
                boolean headerRow = false;
                if (b != null && b.getCellStyle().getFillForegroundColorColor() != null) {
                    if (currentLabel != null) {
                        result.add(new ServiceTeamRaw(currentLabel, lastCost, lastStyle, employees));
                    }
                    currentLabel = b.getStringCellValue().trim();
                    // The project header row also holds the column titles; newer files have extra columns
                    // ("Segmento de Talento", "Tarifa Centro", "Facturación Centro"), so the cost column is found by title.
                    int titled = SheetColumns.find(row, "Facturación Cliente");
                    costCol = titled >= 0 ? titled : DEFAULT_COST_COL;
                    lastCost = null;
                    lastStyle = null;
                    employees = new LinkedHashMap<>();
                    headerRow = true;
                }

                if (!headerRow && currentLabel != null) {
                    String employeeNumber = readEmployeeNumber(row.getCell(0), formatter);
                    if (!employeeNumber.isEmpty() && !employees.containsKey(employeeNumber)) {
                        employees.put(employeeNumber, formatter.formatCellValue(b).trim());
                    }
                }

                Cell h = row.getCell(costCol);
                if (h != null && currentLabel != null && !headerRow) {
                    lastStyle = h.getCellStyle();
                    if (SheetColumns.isNumber(h, evaluator)) {
                        // The last number of the block is its sub-total (Facturación Cliente of the project).
                        lastCost = SheetColumns.number(h, evaluator);
                    }
                }

                boolean emptyRow = true;
                for (int c = 0; c <= Math.max(7, costCol); c++) {
                    Cell cc = row.getCell(c);
                    if (cc != null && cc.getCellType() != CellType.BLANK && !cc.toString().trim().isEmpty()) {
                        emptyRow = false;
                        break;
                    }
                }

                if (emptyRow && currentLabel != null) {
                    result.add(new ServiceTeamRaw(currentLabel, lastCost, lastStyle, employees));
                    currentLabel = null;
                    lastCost = null;
                    lastStyle = null;
                    employees = new LinkedHashMap<>();
                }
            }

            if (currentLabel != null) {
                result.add(new ServiceTeamRaw(currentLabel, lastCost, lastStyle, employees));
            }
        }

        result.removeIf(item -> item.getLabel() == null || item.getLabel().trim().isEmpty());
        return result;
    }

    /**
     * Returns the employee number held in the first column, or "" when the row has none
     * (sub-total rows, labels, blanks...).
     */
    private String readEmployeeNumber(Cell cell, DataFormatter formatter) {
        if (cell == null) {
            return "";
        }
        if (cell.getCellType() == CellType.NUMERIC) {
            double v = cell.getNumericCellValue();
            return v > 0 && v == Math.rint(v) ? String.valueOf((long) v) : "";
        }
        if (cell.getCellType() == CellType.STRING) {
            String v = cell.getStringCellValue().trim();
            if (v.endsWith(".0")) v = v.substring(0, v.length() - 2);
            return v.matches("\\d{3,}") ? v : "";
        }
        return "";
    }

    private Sheet findSheet(Workbook wb, String monthSpanish, boolean fallbackAnyFacturacion) {
        String normalizedTargetMonth = normalize(monthSpanish);
        Sheet firstFacturacion = null;

        for (int i = 0; i < wb.getNumberOfSheets(); i++) {
            Sheet s = wb.getSheetAt(i);
            String normalizedName = normalize(s.getSheetName());
            if (!normalizedName.contains("facturacion")) {
                continue;
            }

            if (firstFacturacion == null) {
                firstFacturacion = s;
            }

            if (normalizedTargetMonth != null && !normalizedTargetMonth.isBlank() && normalizedName.contains(normalizedTargetMonth)) {
                return s;
            }
        }

        if (normalizedTargetMonth != null && !normalizedTargetMonth.isBlank()) {
            return null;
        }

        if (firstFacturacion != null) {
            return firstFacturacion;
        }

        return fallbackAnyFacturacion ? wb.getSheetAt(0) : null;
    }

    private String normalize(String value) {
        if (value == null) {
            return null;
        }
        return Normalizer.normalize(value, Normalizer.Form.NFD)
                .replaceAll("\\p{M}+", "")
                .toLowerCase(Locale.ROOT);
    }
}