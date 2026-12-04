package invoicing.service.month.impl;

import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.time.format.TextStyle;
import java.util.Locale;

import invoicing.service.month.DateProvider;

public class DefaultDateProvider implements DateProvider {
    //get current date
    public String getCurrentDateTime() {
        LocalDateTime now = LocalDateTime.now();

        // Define the formatter
        DateTimeFormatter formatter = DateTimeFormatter.ofPattern("yyyy-MM-dd-HH-mm");

        // Format the date
        return now.format(formatter);
    }

    @Override
    public LocalDate getCurrentDate(String path) {
        // Files are named "yyyy-MM-…" (e.g. "2026-12-Intesa_Nautilus.xlsx"); any other name uses the current month.
        String fileName = new java.io.File(path).getName();
        java.util.regex.Matcher m = java.util.regex.Pattern.compile("^(\\d{4})-(\\d{1,2})\\b").matcher(fileName);
        if (m.find()) {
            int month = Integer.parseInt(m.group(2));
            if (month >= 1 && month <= 12) {
                return LocalDate.of(Integer.parseInt(m.group(1)), month, 1);
            }
        }
        return LocalDate.now().withDayOfMonth(1);
    }

    @Override
    public String getMonthName(LocalDate date, Locale locale) {
        return date.getMonth().getDisplayName(TextStyle.FULL, locale);
    }

    @Override
    public String getMonthNameEnglish(LocalDate date) {
        return getMonthName(date, Locale.US);
    }

    @Override
    public String getMonthNameSpanish(LocalDate date) {
        return getMonthName(date, new Locale("es", "ES"));
    }

    @Override
    public int getYear(LocalDate date) {
        return date.getYear();
    }

    @Override
    public int getMonthValue(LocalDate date) {
        return date.getMonthValue();
    }
}

