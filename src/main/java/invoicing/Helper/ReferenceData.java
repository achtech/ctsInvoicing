package invoicing.Helper;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.IOException;
import java.io.InputStream;
import java.math.BigDecimal;
import java.math.RoundingMode;
import java.text.Normalizer;
import java.util.ArrayList;
import java.util.Collections;
import java.util.HashMap;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.TreeSet;

/**
 * Reference data from Settings.xlsx:
 * - Rate sheet: A = Group ID, B = rate.
 * - Teams sheet: A = Employee ID, B = full name, C = Group ID.
 */
public class ReferenceData {
    /** Reference workbook with the Rate, Teams and Projects sheets. */
    public static final String RESOURCE_FILE = SettingsFile.NAME;
    private static final String RATE_SHEET_NAME = SettingsFile.RATE_SHEET;

    private final Map<String, BigDecimal> groupToRate = new LinkedHashMap<>();
    private final Map<BigDecimal, List<String>> groupsByRate = new HashMap<>();
    private final Map<String, String> groupByEmployee = new HashMap<>();
    private final Map<String, String> nameByEmployee = new HashMap<>();

    public void load(InputStream is) throws IOException {
        try (Workbook wb = new XSSFWorkbook(is)) {
            Sheet sheet = wb.getSheet(RATE_SHEET_NAME);
            if (sheet == null) {
                throw new IOException("Sheet '" + RATE_SHEET_NAME + "' not found in " + RESOURCE_FILE);
            }
            for (Row row : sheet) {
                if (row.getRowNum() == 0) continue; // Skip header
                String groupId = normalizeGroupId(getStringCellValue(row.getCell(0))); // Column A: Group ID
                BigDecimal rate = getBigDecimalFromCell(row.getCell(1));    // Column B: Rate
                if (!groupId.isEmpty() && rate != null && rate.compareTo(BigDecimal.ZERO) > 0) {
                    BigDecimal normalizedRate = normalizeRate(rate);
                    groupToRate.put(groupId, normalizedRate);
                    List<String> groups = groupsByRate.computeIfAbsent(normalizedRate, r -> new ArrayList<>());
                    if (!groups.contains(groupId)) {
                        groups.add(groupId);
                    }
                }
            }
            loadTeams(wb.getSheet(SettingsFile.TEAMS_SHEET));
        }
    }

    private void loadTeams(Sheet sheet) {
        if (sheet == null) {
            return;
        }
        DataFormatter formatter = new DataFormatter(Locale.US);
        for (Row row : sheet) {
            if (row.getRowNum() == 0) continue; // Skip header
            Cell idCell = row.getCell(0);
            String employee = idCell != null && idCell.getCellType() == CellType.NUMERIC
                    ? String.valueOf((long) idCell.getNumericCellValue())
                    : normalizeEmployeeNumber(formatter.formatCellValue(idCell));
            String name = formatter.formatCellValue(row.getCell(1)).trim();
            String group = normalizeGroupId(formatter.formatCellValue(row.getCell(2)));
            if (!employee.isEmpty() && !group.isEmpty()) {
                groupByEmployee.put(employee, group);
                nameByEmployee.put(employee, name);
            }
        }
    }

    public BigDecimal getRateByGroup(String group) {
        return groupToRate.get(normalizeGroupId(group));
    }

    /** Groups whose rate in the Rate sheet is exactly this rate (2 decimals); empty if none. */
    public List<String> getGroupsByRate(BigDecimal rate) {
        if (rate == null) {
            return Collections.emptyList();
        }
        return new ArrayList<>(groupsByRate.getOrDefault(normalizeRate(rate), Collections.emptyList()));
    }

    /** All Group IDs of the Rate sheet, sorted. */
    public List<String> getAllGroups() {
        return new ArrayList<>(new TreeSet<>(groupToRate.keySet()));
    }

    /** Group of this employee in the Teams sheet, or null when the employee is not listed. */
    public String getGroupByEmployee(String employeeNumber) {
        return groupByEmployee.get(normalizeEmployeeNumber(employeeNumber));
    }

    /** Employee number → full name from the Teams sheet. */
    public Map<String, String> getEmployeeNames() {
        return new HashMap<>(nameByEmployee);
    }

    /** Adds (or replaces) an employee in memory, e.g. after the user chose its group. */
    public void putTeamMember(String employeeNumber, String fullName, String groupId) {
        String employee = normalizeEmployeeNumber(employeeNumber);
        groupByEmployee.put(employee, normalizeGroupId(groupId));
        nameByEmployee.put(employee, fullName == null ? "" : fullName.trim());
    }

    /** Removes all whitespace so "APP-BI - 10" and "APP-BI-10" are the same group. */
    public static String normalizeGroupId(String groupId) {
        return groupId == null ? "" : groupId.replaceAll("\\s+", "");
    }

    /** "276878.0" and " 276878 " both become "276878". */
    public static String normalizeEmployeeNumber(String value) {
        if (value == null) {
            return "";
        }
        String v = value.trim();
        return v.endsWith(".0") ? v.substring(0, v.length() - 2) : v;
    }

    /** Lower case, no accents, single spaces: used to compare employee names. */
    public static String normalizeName(String value) {
        if (value == null) {
            return "";
        }
        return Normalizer.normalize(value, Normalizer.Form.NFD)
                .replaceAll("\\p{M}+", "")
                .replaceAll("\\s+", " ")
                .trim()
                .toLowerCase(Locale.ROOT);
    }

    private static BigDecimal normalizeRate(BigDecimal rate) {
        return rate.setScale(2, RoundingMode.HALF_UP);
    }

    private static BigDecimal getBigDecimalFromCell(Cell cell) {
        if (cell == null || cell.getCellType() == CellType.BLANK) {
            return null;
        }
        CellType type = (cell.getCellType() == CellType.FORMULA)
                ? cell.getCachedFormulaResultType()
                : cell.getCellType();
        if (type == CellType.NUMERIC) {
            return new BigDecimal(String.valueOf(cell.getNumericCellValue()));
        } else if (type == CellType.STRING) {
            try {
                return new BigDecimal(cell.getStringCellValue().trim().replace(',', '.'));
            } catch (NumberFormatException e) {
                return null;
            }
        }
        return null;
    }

    private static String getStringCellValue(Cell cell) {
        if (cell == null) return null;
        if (cell.getCellType() == CellType.STRING) {
            return cell.getStringCellValue().trim();
        } else if (cell.getCellType() == CellType.NUMERIC) {
            return String.valueOf((int) cell.getNumericCellValue());
        }
        return null;
    }
}
