package invoicing.Helper;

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
 * Moroccan bank holidays used by the Monthly report, saved in ~/.ctsinvoicing/bank-holidays.txt.
 * <p>
 * One holiday per line, the date first, then an optional name:
 * <ul>
 *     <li>{@code 01/01 New Year's Day}: every year on that day (fixed-date holidays)</li>
 *     <li>{@code 20/03/2027 Eid al-Fitr}: that year only (Eid, the Prophet's birthday and the
 *     other holidays that move every year)</li>
 * </ul>
 * Lines starting with {@code #} are comments.
 */
public class BankHolidays {

    private static final String FILE_NAME = "bank-holidays.txt";

    private static final Pattern LINE = Pattern.compile(
            "^(\\d{1,2})[/.-](\\d{1,2})(?:[/.-](\\d{4}))?(?:\\s+(.*))?$");

    public static final String DEFAULT_TEXT = String.join(System.lineSeparator(),
            "# Moroccan bank holidays used by the Monthly report.",
            "# One holiday per line: the date, then its name.",
            "#   dd/MM       every year (fixed-date holidays)",
            "#   dd/MM/yyyy  that year only: add Eid al-Fitr, Eid al-Adha, Islamic New Year",
            "#               and the Prophet's birthday here each year, one line per day off.",
            "01/01 New Year's Day",
            "11/01 Independence Manifesto Day",
            "14/01 Amazigh New Year",
            "01/05 Labour Day",
            "30/07 Throne Day",
            "14/08 Oued Ed-Dahab Day",
            "20/08 Revolution of the King and the People",
            "21/08 Youth Day",
            "31/10 Unity Day",
            "06/11 Green March",
            "18/11 Independence Day",
            "");

    private final Path folder;

    public BankHolidays() {
        this(Path.of(System.getProperty("user.home", "."), ".ctsinvoicing"));
    }

    public BankHolidays(Path folder) {
        this.folder = folder;
    }

    public Path getFile() {
        return folder.resolve(FILE_NAME);
    }

    /** The saved text, or the default list when nothing was saved yet. */
    public String loadText() {
        Path file = getFile();
        if (!Files.exists(file)) {
            return DEFAULT_TEXT;
        }
        try {
            return Files.readString(file, StandardCharsets.UTF_8).replace("﻿", "");
        } catch (IOException e) {
            System.err.println("Unable to read " + file + ": " + e.getMessage());
            return DEFAULT_TEXT;
        }
    }

    public void saveText(String text) throws IOException {
        Files.createDirectories(folder);
        Files.writeString(getFile(), text == null ? "" : text, StandardCharsets.UTF_8);
    }

    /** Lines that are neither blank, comments nor valid dates, to warn about before saving. */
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
        return daysOff(loadText(), month);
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
