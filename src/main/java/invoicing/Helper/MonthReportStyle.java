package invoicing.Helper;

import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.VerticalAlignment;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFCellStyle;
import org.apache.poi.xssf.usermodel.XSSFColor;
import org.apache.poi.xssf.usermodel.XSSFFont;

import java.time.DayOfWeek;
import java.time.LocalDate;
import java.time.YearMonth;
import java.time.format.TextStyle;
import java.util.HashMap;
import java.util.Locale;
import java.util.Map;

/**
 * "Navy classic" look of the Monthly report (per-project files and the all-projects report).
 * Styles are created once per workbook and cached, so a large report doesn't run out of cell styles.
 */
public class MonthReportStyle {

    public static final String TITLE_PREFIX = "Monthly report";
    public static final String LEGEND_LABEL = "Legend";

    private static final String NAVY = "1F3864";
    private static final String HEADER_BLUE = "2F5597";
    private static final String WEEKDAY_FILL = "D9E1F2";
    private static final String GRID = "C9CED6";
    private static final String ZEBRA = "F7F9FC";
    private static final String WEEKEND = "E7E9EE";
    private static final String HOLIDAY = "2563EB";
    private static final String VACATION = "C6EFCE";
    private static final String VACATION_TEXT = "006100";
    private static final String SICK = "F8CBAD";
    private static final String SICK_TEXT = "833C0B";
    private static final String ABSENCE = "E06666";
    private static final String CURRENCY = "#,##0.00 €";

    /** Kinds of day cell, each with its own look. */
    public enum Day { VALUE, WEEKEND, HOLIDAY, VACATION, SICK, ABSENCE }

    private final Workbook wb;
    private final Map<String, CellStyle> cache = new HashMap<>();

    private static final Map<Workbook, MonthReportStyle> BY_WORKBOOK = new java.util.WeakHashMap<>();

    private MonthReportStyle(Workbook wb) {
        this.wb = wb;
    }

    /** The styles of {@code wb}, created on first use and then shared by every sheet of the workbook. */
    public static synchronized MonthReportStyle of(Workbook wb) {
        return BY_WORKBOOK.computeIfAbsent(wb, MonthReportStyle::new);
    }

    // ------------------------------------------------------------------ styles

    public CellStyle title() {
        return cache.computeIfAbsent("title", k -> {
            XSSFCellStyle s = (XSSFCellStyle) wb.createCellStyle();
            s.setFont(font(true, 14, NAVY));
            s.setAlignment(HorizontalAlignment.LEFT);
            s.setVerticalAlignment(VerticalAlignment.CENTER);
            return s;
        });
    }

    public CellStyle legendText() {
        return cache.computeIfAbsent("legendText", k -> {
            XSSFCellStyle s = (XSSFCellStyle) wb.createCellStyle();
            s.setFont(font(false, 9, "595959"));
            s.setAlignment(HorizontalAlignment.LEFT);
            s.setVerticalAlignment(VerticalAlignment.CENTER);
            return s;
        });
    }

    public CellStyle band() {
        return cache.computeIfAbsent("band", k -> fill(base(HorizontalAlignment.LEFT, true, 12, "FFFFFF"), NAVY, NAVY));
    }

    public CellStyle bandNumber() {
        return cache.computeIfAbsent("bandNumber", k -> fill(base(HorizontalAlignment.CENTER, true, 11, "FFFFFF"), NAVY, NAVY));
    }

    public CellStyle bandCurrency() {
        return cache.computeIfAbsent("bandCurrency", k -> {
            XSSFCellStyle s = fill(base(HorizontalAlignment.RIGHT, true, 11, "FFFFFF"), NAVY, NAVY);
            s.setDataFormat(wb.createDataFormat().getFormat(CURRENCY));
            return s;
        });
    }

    public CellStyle header() {
        return cache.computeIfAbsent("header", k -> fill(base(HorizontalAlignment.CENTER, true, 11, "FFFFFF"), HEADER_BLUE, HEADER_BLUE));
    }

    public CellStyle headerLeft() {
        return cache.computeIfAbsent("headerLeft", k -> fill(base(HorizontalAlignment.LEFT, true, 11, "FFFFFF"), HEADER_BLUE, HEADER_BLUE));
    }

    public CellStyle weekday() {
        return cache.computeIfAbsent("weekday", k -> fill(base(HorizontalAlignment.CENTER, false, 9, NAVY), WEEKDAY_FILL, GRID));
    }

    public CellStyle text(boolean zebra) {
        return cache.computeIfAbsent("text" + zebra, k -> zebra(base(HorizontalAlignment.LEFT, false, 11, "000000"), zebra));
    }

    public CellStyle center(boolean zebra) {
        return cache.computeIfAbsent("center" + zebra, k -> zebra(base(HorizontalAlignment.CENTER, false, 11, "000000"), zebra));
    }

    public CellStyle category(boolean zebra) {
        return cache.computeIfAbsent("category" + zebra, k -> zebra(base(HorizontalAlignment.CENTER, false, 11, NAVY), zebra));
    }

    public CellStyle currency(boolean zebra) {
        return cache.computeIfAbsent("currency" + zebra, k -> {
            XSSFCellStyle s = zebra(base(HorizontalAlignment.RIGHT, false, 11, "000000"), zebra);
            s.setDataFormat(wb.createDataFormat().getFormat(CURRENCY));
            return s;
        });
    }

    public CellStyle day(Day kind, boolean zebra) {
        return cache.computeIfAbsent("day" + kind + zebra, k -> {
            switch (kind) {
                case WEEKEND:
                    return fill(base(HorizontalAlignment.CENTER, false, 11, "000000"), WEEKEND, GRID);
                case HOLIDAY:
                    return fill(base(HorizontalAlignment.CENTER, true, 11, "FFFFFF"), HOLIDAY, GRID);
                case VACATION:
                    return fill(base(HorizontalAlignment.CENTER, true, 11, VACATION_TEXT), VACATION, GRID);
                case SICK:
                    return fill(base(HorizontalAlignment.CENTER, true, 11, SICK_TEXT), SICK, GRID);
                case ABSENCE:
                    return fill(base(HorizontalAlignment.CENTER, true, 11, "FFFFFF"), ABSENCE, GRID);
                default:
                    return zebra(base(HorizontalAlignment.CENTER, false, 11, "000000"), zebra);
            }
        });
    }

    public CellStyle totalBlank() {
        return cache.computeIfAbsent("totalBlank", k -> {
            XSSFCellStyle s = (XSSFCellStyle) wb.createCellStyle();
            s.setBorderTop(BorderStyle.MEDIUM);
            s.setTopBorderColor(color(NAVY));
            return s;
        });
    }

    public CellStyle totalLabel() {
        return cache.computeIfAbsent("totalLabel", k -> total(HorizontalAlignment.RIGHT));
    }

    public CellStyle totalNumber() {
        return cache.computeIfAbsent("totalNumber", k -> total(HorizontalAlignment.CENTER));
    }

    public CellStyle totalCurrency() {
        return cache.computeIfAbsent("totalCurrency", k -> {
            XSSFCellStyle s = total(HorizontalAlignment.RIGHT);
            s.setDataFormat(wb.createDataFormat().getFormat(CURRENCY));
            return s;
        });
    }

    public CellStyle grand() {
        return cache.computeIfAbsent("grand", k -> fill(base(HorizontalAlignment.RIGHT, true, 12, "FFFFFF"), NAVY, NAVY));
    }

    public CellStyle grandNumber() {
        return cache.computeIfAbsent("grandNumber", k -> fill(base(HorizontalAlignment.CENTER, true, 12, "FFFFFF"), NAVY, NAVY));
    }

    public CellStyle grandCurrency() {
        return cache.computeIfAbsent("grandCurrency", k -> {
            XSSFCellStyle s = fill(base(HorizontalAlignment.RIGHT, true, 12, "FFFFFF"), NAVY, NAVY);
            s.setDataFormat(wb.createDataFormat().getFormat(CURRENCY));
            return s;
        });
    }

    /** Style of a day cell from its value: F, V, S, A, a weekend, or a plain day. */
    public CellStyle dayFor(String value, boolean weekend, boolean zebra) {
        String v = value == null ? "" : value.trim().toUpperCase(Locale.ROOT);
        switch (v) {
            case "F":
                return day(Day.HOLIDAY, zebra);
            case "V":
                return day(Day.VACATION, zebra);
            case "S":
                return day(Day.SICK, zebra);
            case "A":
                return day(Day.ABSENCE, zebra);
            default:
                return day(weekend ? Day.WEEKEND : Day.VALUE, zebra);
        }
    }

    // ------------------------------------------------------------------ layout helpers

    /** Writes the title row and the legend row at {@code startRow}; returns the next free row (after a spacer). */
    public int writeTitleAndLegend(Sheet sheet, int startRow, String monthLabel) {
        Row title = sheet.createRow(startRow);
        title.setHeightInPoints(24f);
        Cell t = title.createCell(0);
        t.setCellValue(TITLE_PREFIX + " · " + monthLabel);
        t.setCellStyle(title());

        Row legend = sheet.createRow(startRow + 1);
        legend.setHeightInPoints(16f);
        Cell l = legend.createCell(0);
        l.setCellValue(LEGEND_LABEL);
        l.setCellStyle(legendText());
        Object[][] keys = {
                {"F", Day.HOLIDAY, "Bank holiday"},
                {"V", Day.VACATION, "Vacation"},
                {"S", Day.SICK, "Sick leave"},
                {"A", Day.ABSENCE, "Legal absence"},
                {"", Day.WEEKEND, "Weekend"}};
        int col = 4;
        for (Object[] key : keys) {
            Cell swatch = legend.createCell(col);
            swatch.setCellValue((String) key[0]);
            swatch.setCellStyle(day((Day) key[1], false));
            Cell label = legend.createCell(col + 1);
            label.setCellValue((String) key[2]);
            label.setCellStyle(legendText());
            col += 5;
        }
        return startRow + 3;
    }

    /** Project band: name on the left, the project's hours and cost (filled later) on the right. */
    public Row writeBand(Sheet sheet, int rowIndex, String projectName, int hoursCol, int costCol) {
        Row band = sheet.createRow(rowIndex);
        band.setHeightInPoints(21f);
        for (int c = 0; c <= costCol; c++) {
            band.createCell(c).setCellStyle(c == hoursCol ? bandNumber() : c == costCol ? bandCurrency() : band());
        }
        band.getCell(0).setCellValue(projectName);
        sheet.addMergedRegion(new CellRangeAddress(rowIndex, rowIndex, 0, 3));
        return band;
    }

    /** Column header row (Empl. N°, Person, Category, Rate, 1..n, Working Hours, Cost) and the weekday row under it. */
    public int writeHeaders(Sheet sheet, int rowIndex, YearMonth month, int nbrDays) {
        int firstDayCol = 4;
        int hoursCol = firstDayCol + nbrDays;
        Row header = sheet.createRow(rowIndex);
        header.setHeightInPoints(19f);
        String[] names = {"Empl. N°", "Person", "Category", "Rate"};
        for (int i = 0; i < names.length; i++) {
            Cell c = header.createCell(i);
            c.setCellValue(names[i]);
            c.setCellStyle(i == 1 ? headerLeft() : header());
        }
        for (int d = 1; d <= nbrDays; d++) {
            Cell c = header.createCell(firstDayCol + d - 1);
            c.setCellValue(d);
            c.setCellStyle(header());
        }
        Cell hours = header.createCell(hoursCol);
        hours.setCellValue("Working Hours");
        hours.setCellStyle(header());
        Cell cost = header.createCell(hoursCol + 1);
        cost.setCellValue("Cost (Euro)");
        cost.setCellStyle(header());

        Row weekdays = sheet.createRow(rowIndex + 1);
        weekdays.setHeightInPoints(14f);
        for (int c = 0; c <= hoursCol + 1; c++) {
            weekdays.createCell(c).setCellStyle(weekday());
        }
        for (int d = 1; d <= nbrDays; d++) {
            DayOfWeek dow = month.atDay(d).getDayOfWeek();
            weekdays.getCell(firstDayCol + d - 1).setCellValue(dow.getDisplayName(TextStyle.SHORT, Locale.US).substring(0, 2));
        }
        return rowIndex + 2;
    }

    public static boolean isWeekend(YearMonth month, int day) {
        if (day < 1 || day > month.lengthOfMonth()) {
            return false;
        }
        DayOfWeek dow = LocalDate.of(month.getYear(), month.getMonthValue(), day).getDayOfWeek();
        return dow == DayOfWeek.SATURDAY || dow == DayOfWeek.SUNDAY;
    }

    public static void setColumnWidths(Sheet sheet, int nbrDays) {
        sheet.setColumnWidth(0, 11 * 256);
        sheet.setColumnWidth(1, 32 * 256);
        sheet.setColumnWidth(2, 14 * 256);
        sheet.setColumnWidth(3, 10 * 256);
        for (int i = 0; i < nbrDays; i++) {
            sheet.setColumnWidth(4 + i, 5 * 256 + 128);
        }
        sheet.setColumnWidth(4 + nbrDays, 14 * 256);
        sheet.setColumnWidth(5 + nbrDays, 14 * 256);
        sheet.setDisplayGridlines(false);
    }

    // ------------------------------------------------------------------ internals

    private XSSFCellStyle total(HorizontalAlignment align) {
        XSSFCellStyle s = (XSSFCellStyle) wb.createCellStyle();
        s.setFont(font(true, 11, NAVY));
        s.setAlignment(align);
        s.setVerticalAlignment(VerticalAlignment.CENTER);
        s.setBorderTop(BorderStyle.MEDIUM);
        s.setTopBorderColor(color(NAVY));
        return s;
    }

    private XSSFCellStyle base(HorizontalAlignment align, boolean bold, int size, String fontColor) {
        XSSFCellStyle s = (XSSFCellStyle) wb.createCellStyle();
        s.setFont(font(bold, size, fontColor));
        s.setAlignment(align);
        s.setVerticalAlignment(VerticalAlignment.CENTER);
        s.setBorderTop(BorderStyle.THIN);
        s.setBorderBottom(BorderStyle.THIN);
        s.setBorderLeft(BorderStyle.THIN);
        s.setBorderRight(BorderStyle.THIN);
        XSSFColor grid = color(GRID);
        s.setTopBorderColor(grid);
        s.setBottomBorderColor(grid);
        s.setLeftBorderColor(grid);
        s.setRightBorderColor(grid);
        return s;
    }

    private XSSFCellStyle fill(XSSFCellStyle s, String fillHex, String borderHex) {
        s.setFillForegroundColor(color(fillHex));
        s.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        XSSFColor border = color(borderHex);
        s.setTopBorderColor(border);
        s.setBottomBorderColor(border);
        s.setLeftBorderColor(border);
        s.setRightBorderColor(border);
        return s;
    }

    private XSSFCellStyle zebra(XSSFCellStyle s, boolean zebra) {
        if (zebra) {
            s.setFillForegroundColor(color(ZEBRA));
            s.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        }
        return s;
    }

    private final Map<String, Font> fonts = new HashMap<>();

    private Font font(boolean bold, int size, String hex) {
        return fonts.computeIfAbsent(bold + "|" + size + "|" + hex, k -> {
            XSSFFont f = (XSSFFont) wb.createFont();
            f.setBold(bold);
            f.setFontHeightInPoints((short) size);
            f.setColor(color(hex));
            return f;
        });
    }

    private static XSSFColor color(String hex) {
        int v = Integer.parseInt(hex, 16);
        return new XSSFColor(new byte[]{(byte) (v >> 16), (byte) (v >> 8), (byte) v}, null);
    }
}
