package invoicing.Helper;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;

import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.time.DateTimeException;
import java.time.LocalDate;
import java.time.MonthDay;
import java.time.YearMonth;
import java.util.ArrayList;
import java.util.List;
import java.util.Set;
import java.util.TreeSet;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * Moroccan bank holidays used by the Monthly report, saved in the Bank Holidays sheet of the shared
 * Settings.xlsx workbook (A = Date, B = Name).
 * <p>
 * The date is text:
 * <ul>
 *     <li>{@code 01/01}: every year on that day (fixed-date holidays)</li>
 *     <li>{@code 20/03/2027}: that year only (Eid, the Prophet's birthday and the
 *     other holidays that move every year)</li>
 * </ul>
 * Older versions kept them in ~/.ctsinvoicing/bank-holidays.txt; {@link SettingsMigration} copies them once.
 */
public class BankHolidays {

    static final String LEGACY_FILE_NAME = "bank-holidays.txt";

    public static final List<String> HEADER = List.of("Date", "Name");

    private String cachedText;

    private static final Pattern LINE = Pattern.compile(
            "^(\\d{1,2})[/.-](\\d{1,2})(?:[/.-](\\d{4}))?(?:\\s+(.*))?$");

    /** The fixed-date holidays, as rows of the Bank Holidays sheet. */
    public static final List<List<String>> DEFAULT_ROWS = List.of(
            List.of("01/01", "New Year's Day"),
            List.of("11/01", "Independence Manifesto Day"),
            List.of("14/01", "Amazigh New Year"),
            List.of("01/05", "Labour Day"),
            List.of("30/07", "Throne Day"),
            List.of("14/08", "Oued Ed-Dahab Day"),
            List.of("20/08", "Revolution of the King and the People"),
            List.of("21/08", "Youth Day"),
            List.of("31/10", "Unity Day"),
            List.of("06/11", "Green March"),
            List.of("18/11", "Independence Day")
    );

    /** The saved holidays as rows (date, name), or the fixed-date holidays when the sheet is missing. */
    public List<List<String>> loadRows() {
        List<List<String>> rows = SettingsFile.readRows(SettingsFile.BANK_HOLIDAYS_SHEET);
        return rows == null ? DEFAULT_ROWS : rows;
    }

    public void saveRows(List<List<String>> rows) throws IOException {
        List<List<String>> clean = new ArrayList<>();
        for (List<String> row : rows) {
            String date = row.isEmpty() || row.get(0) == null ? "" : row.get(0).trim();
            String name = row.size() < 2 || row.get(1) == null ? "" : row.get(1).trim();
            if (!date.isEmpty() || !name.isEmpty()) clean.add(List.of(date, name));
        }
        SettingsFile.update(wb -> {
            SettingsFile.writeRows(wb, SettingsFile.BANK_HOLIDAYS_SHEET, HEADER, clean);
            keepDatesAsText(wb);
        });
    }

    /** Formats the Date column as text, so Excel doesn't turn 01/01 into a date of one year. */
    public static void keepDatesAsText(Workbook wb) {
        Sheet sheet = wb.getSheet(SettingsFile.BANK_HOLIDAYS_SHEET);
        if (sheet == null) return;
        CellStyle text = wb.createCellStyle();
        text.setDataFormat(wb.createDataFormat().getFormat("@"));
        sheet.setDefaultColumnStyle(0, text);
        for (Row row : sheet) {
            Cell cell = row.getCell(0);
            if (cell != null && row.getRowNum() > 0) cell.setCellStyle(text);
        }
    }

    /** The saved holidays as "date name" lines. */
    public String loadText() {
        return toText(loadRows());
    }

    static String toText(List<List<String>> rows) {
        StringBuilder sb = new StringBuilder();
        for (List<String> row : rows) {
            String date = row.isEmpty() ? "" : row.get(0).trim();
            String name = row.size() < 2 ? "" : row.get(1).trim();
            sb.append(date).append(name.isEmpty() ? "" : " " + name).append(System.lineSeparator());
        }
        return sb.toString();
    }

    /** Rows (date, name) of the former ~/.ctsinvoicing/bank-holidays.txt, comments left out. */
    static List<List<String>> readLegacyRows(Path file) throws IOException {
        List<List<String>> rows = new ArrayList<>();
        for (String raw : Files.readString(file, StandardCharsets.UTF_8).replace("\uFEFF", "").split("\\R")) {
            String line = raw.trim();
            if (line.isEmpty() || line.startsWith("#")) continue;
            String[] parts = line.split("\\s+", 2);
            rows.add(List.of(parts[0], parts.length > 1 ? parts[1].trim() : ""));
        }
        return rows;
    }

    /** Dates of the rows that aren't valid (dd/MM or dd/MM/yyyy), to warn about before saving. */
    public static List<String> invalidDates(List<List<String>> rows) {
        List<String> invalid = new ArrayList<>();
        for (List<String> row : rows) {
            String date = row.isEmpty() || row.get(0) == null ? "" : row.get(0).trim();
            String name = row.size() < 2 || row.get(1) == null ? "" : row.get(1).trim();
            if (date.isEmpty() && name.isEmpty()) continue;
            if (date.contains(" ") || parse(date, 2000) == null) {
                invalid.add(date.isEmpty() ? "(no date) " + name : date);
            }
        }
        return invalid;
    }

    /** Lines that are neither blank, comments nor valid dates. */
    public static List<String> invalidLines(String text) {
        List<String> invalid = new ArrayList<>();
        for (String raw : text.split("\\R")) {
            String line = raw.trim();
            if (line.isEmpty() || line.startsWith("#")) {
                continue;
            }
            if (parse(line, 2000) == null) {
                invalid.add(line);
            }
        }
        return invalid;
    }

    /** Days of {@code month} (1 to 31) that are bank holidays. */
    public Set<Integer> daysOff(YearMonth month) {
        if (cachedText == null) {
            cachedText = loadText(); // read once per report, not once per project
        }
        return daysOff(cachedText, month);
    }

    static Set<Integer> daysOff(String text, YearMonth month) {
        Set<Integer> days = new TreeSet<>();
        for (String raw : text.split("\\R")) {
            String line = raw.trim();
            if (line.isEmpty() || line.startsWith("#")) {
                continue;
            }
            LocalDate date = parse(line, month.getYear());
            if (date != null && YearMonth.from(date).equals(month)) {
                days.add(date.getDayOfMonth());
            }
        }
        return days;
    }

    /** The date of a line, in {@code defaultYear} for a dd/MM line; null when the line isn't a date. */
    private static LocalDate parse(String line, int defaultYear) {
        Matcher m = LINE.matcher(line);
        if (!m.matches()) {
            return null;
        }
        try {
            int day = Integer.parseInt(m.group(1));
            int month = Integer.parseInt(m.group(2));
            if (m.group(3) == null) {
                MonthDay md = MonthDay.of(month, day);
                return md.isValidYear(defaultYear) ? md.atYear(defaultYear) : null;
            }
            return LocalDate.of(Integer.parseInt(m.group(3)), month, day);
        } catch (DateTimeException | NumberFormatException e) {
            return null;
        }
    }

    /**
     * The year of a month given without one (sheet names carry no year): the year that puts the month
     * closest to today, so in November 2026, January is January 2027.
     */
    public static int yearClosestToToday(int month) {
        LocalDate today = LocalDate.now();
        int current = today.getYear() * 12 + today.getMonthValue() - 1;
        int bestYear = today.getYear();
        for (int year = today.getYear() - 1; year <= today.getYear() + 1; year++) {
            int candidate = year * 12 + month - 1;
            if (Math.abs(candidate - current) < Math.abs(bestYear * 12 + month - 1 - current)) {
                bestYear = year;
            }
        }
        return bestYear;
    }
}
