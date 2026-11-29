package invoicing.Helper;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.ByteArrayInputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.nio.file.Files;
import java.nio.file.StandardCopyOption;
import java.text.SimpleDateFormat;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.prefs.Preferences;
import java.util.regex.Pattern;

/**
 * Locates the shared Settings.xlsx workbook and saves changes into it.
 * <p>
 * Sheets: Rate, Teams and Projects (reference data), plus Saved EXT, Management FTE and Bank Holidays
 * (the settings edited from the dashboard). The file is committed in the repository, so everyone who
 * pulls it gets the same settings.
 * <p>
 * The editable copy is, in this order: Settings.xlsx in the settings folder chosen in the app (the installed
 * app asks for it on first start, typically a synced folder such as OneDrive), src/main/resources/Settings.xlsx
 * when the app runs from the project folder, otherwise Settings.xlsx in the working directory (created from the
 * copy bundled in the JAR on the first save). When no editable copy exists, the bundled copy is read.
 */
public final class SettingsFile {
    public static final String NAME = "Settings.xlsx";
    /** Former name of the workbook, still read when no Settings.xlsx exists next to the application. */
    public static final String LEGACY_NAME = "Rates.xlsx";

    public static final String RATE_SHEET = "Rate";
    public static final String TEAMS_SHEET = "Teams";
    public static final String PROJECTS_SHEET = "Projects";
    public static final String SAVED_EXT_SHEET = "Saved EXT";
    public static final String MANAGEMENT_SHEET = "Management FTE";
    public static final String BANK_HOLIDAYS_SHEET = "Bank Holidays";

    private static final Pattern NUMBER = Pattern.compile("-?(0|[1-9]\\d*)(\\.\\d+)?");

    private SettingsFile() {
    }

    /** A change applied to the workbook before it is written. */
    public interface Change {
        void apply(Workbook wb) throws IOException;
    }

    /** A new row for the Teams sheet. */
    public static final class TeamMember {
        final String employeeNumber;
        final String fullName;
        final String groupId;

        public TeamMember(String employeeNumber, String fullName, String groupId) {
            this.employeeNumber = employeeNumber;
            this.fullName = fullName;
            this.groupId = groupId;
        }
    }

    private static final String FOLDER_KEY = "settingsFolder";
    private static final Preferences PREFS = Preferences.userNodeForPackage(SettingsFile.class);

    /** True when the app runs from the Windows installer (jpackage sets this property in its launcher). */
    public static boolean isInstalledApp() {
        return System.getProperty("jpackage.app-path") != null;
    }

    /** The settings folder chosen in the app, or null when none was chosen. */
    public static File configuredFolder() {
        String path = PREFS.get(FOLDER_KEY, "");
        return path.isBlank() ? null : new File(path);
    }

    /** A suggested settings folder: Documents\Italy Invoice in the user's home folder. */
    public static File defaultFolder() {
        File home = new File(System.getProperty("user.home", "."));
        File documents = new File(home, "Documents");
        return new File(documents.isDirectory() ? documents : home, "Italy Invoice");
    }

    /**
     * Uses Settings.xlsx in this folder from now on. When the folder has no Settings.xlsx yet, the current
     * settings (or the copy bundled in the application) are copied there first.
     *
     * @return the Settings.xlsx in the folder
     */
    public static synchronized File useFolder(File folder) throws IOException {
        File target = new File(folder, NAME);
        if (!target.isFile()) {
            Files.createDirectories(folder.toPath());
            Files.write(target.toPath(), readBytes());
        }
        PREFS.put(FOLDER_KEY, folder.getAbsolutePath());
        try {
            PREFS.flush();
        } catch (java.util.prefs.BackingStoreException e) {
            throw new IOException("Unable to remember the settings folder: " + e.getMessage(), e);
        }
        return target;
    }

    /** The editable Settings.xlsx (it may not exist yet). */
    public static File editableFile() {
        File folder = configuredFolder();
        if (folder != null) {
            return new File(folder, NAME).getAbsoluteFile();
        }
        File projectCopy = new File(resourcesFolder(), NAME);
        if (projectCopy.isFile()) {
            return projectCopy;
        }
        return new File(NAME).getAbsoluteFile();
    }

    private static File resourcesFolder() {
        return new File("src" + File.separator + "main" + File.separator + "resources");
    }

    /** A Rates.xlsx left next to the application by an older version, read until Settings.xlsx is saved. */
    private static File legacyFile() {
        File file = new File(LEGACY_NAME).getAbsoluteFile();
        return file.isFile() ? file : null;
    }

    /** Opens the editable Settings.xlsx when it exists, otherwise the copy bundled in the JAR. */
    public static InputStream open() throws IOException {
        return new ByteArrayInputStream(readBytes());
    }

    /** Short description of where Settings.xlsx is read from, for logs. */
    public static String describeSource() {
        File file = editableFile();
        if (file.isFile()) {
            return file.getAbsolutePath();
        }
        File legacy = legacyFile();
        return legacy != null ? legacy.getAbsolutePath() : NAME + " (bundled in the application)";
    }

    private static synchronized byte[] readBytes() throws IOException {
        File file = editableFile();
        if (file.isFile()) {
            return Files.readAllBytes(file.toPath());
        }
        File legacy = legacyFile();
        if (legacy != null) {
            return Files.readAllBytes(legacy.toPath());
        }
        try (InputStream is = SettingsFile.class.getClassLoader().getResourceAsStream(NAME)) {
            if (is == null) {
                throw new IOException(NAME + " not found next to the application nor inside it");
            }
            return is.readAllBytes();
        }
    }

    /**
     * Reads the workbook, applies the change and writes it back to {@link #editableFile()}.
     *
     * @return the file that was written
     * @throws IOException for example when Settings.xlsx is open in Excel
     */
    public static synchronized File update(Change change) throws IOException {
        File target = editableFile();
        byte[] content = readBytes();
        try (Workbook wb = new XSSFWorkbook(new ByteArrayInputStream(content))) {
            change.apply(wb);
            File parent = target.getAbsoluteFile().getParentFile();
            Files.createDirectories(parent.toPath());
            File temp = File.createTempFile("Settings", ".xlsx", parent);
            try {
                try (FileOutputStream out = new FileOutputStream(temp)) {
                    wb.write(out);
                }
                Files.move(temp.toPath(), target.toPath(), StandardCopyOption.REPLACE_EXISTING);
            } finally {
                Files.deleteIfExists(temp.toPath());
            }
        }
        return target;
    }

    // ---------------------------------------------------------------------
    // Generic sheet access, used by the settings sheets and the Settings dialog
    // ---------------------------------------------------------------------

    /** A sheet read as text: the header row, then the data rows. */
    public static final class SheetData {
        public final String name;
        public final List<String> header;
        public final List<List<String>> rows;

        public SheetData(String name, List<String> header, List<List<String>> rows) {
            this.name = name;
            this.header = header;
            this.rows = rows;
        }
    }

    /** Every sheet of the workbook, in workbook order. */
    public static List<SheetData> readAllSheets() throws IOException {
        List<SheetData> result = new ArrayList<>();
        try (Workbook wb = new XSSFWorkbook(open())) {
            for (Sheet sheet : wb) {
                result.add(readSheet(sheet));
            }
        }
        return result;
    }

    /** The sheet's data rows as text, or null when the workbook has no such sheet. */
    public static List<List<String>> readRows(String sheetName) {
        try (Workbook wb = new XSSFWorkbook(open())) {
            Sheet sheet = wb.getSheet(sheetName);
            return sheet == null ? null : readSheet(sheet).rows;
        } catch (IOException e) {
            System.err.println("Unable to read " + describeSource() + ": " + e.getMessage());
            return null;
        }
    }

    static SheetData readSheet(Sheet sheet) {
        DataFormatter formatter = new DataFormatter(Locale.US);
        int columns = 0;
        for (Row row : sheet) {
            columns = Math.max(columns, row.getLastCellNum());
        }
        List<String> header = new ArrayList<>();
        List<List<String>> rows = new ArrayList<>();
        Row first = sheet.getRow(sheet.getFirstRowNum());
        for (int c = 0; c < columns; c++) {
            header.add(first == null ? "" : text(formatter, first.getCell(c)));
        }
        for (int r = sheet.getFirstRowNum() + 1; r <= sheet.getLastRowNum(); r++) {
            Row row = sheet.getRow(r);
            List<String> values = new ArrayList<>();
            boolean blank = true;
            for (int c = 0; c < columns; c++) {
                String v = row == null ? "" : text(formatter, row.getCell(c));
                values.add(v);
                blank &= v.isEmpty();
            }
            if (!blank) {
                rows.add(values);
            }
        }
        return new SheetData(sheet.getSheetName(), header, rows);
    }

    private static String text(DataFormatter formatter, Cell cell) {
        if (cell == null) return "";
        if (cell.getCellType() == CellType.NUMERIC) {
            if (DateUtil.isCellDateFormatted(cell)) {
                // A date typed in Excel, for example in the Bank Holidays sheet.
                return new SimpleDateFormat("dd/MM/yyyy", Locale.ROOT).format(cell.getDateCellValue());
            }
            double v = cell.getNumericCellValue();
            if (v == Math.rint(v) && Math.abs(v) < 1e15) {
                return String.valueOf((long) v);
            }
        }
        return formatter.formatCellValue(cell).trim();
    }

    /**
     * Writes the rows under the header of the sheet, creating the sheet when missing. Cells that keep their
     * text are left untouched (format and type kept); changed cells get the new value, as a number when the
     * text is a plain number. Rows after the last one are removed.
     */
    public static void writeRows(Workbook wb, String sheetName, List<String> header, List<List<String>> rows) {
        Sheet sheet = wb.getSheet(sheetName);
        boolean created = sheet == null;
        if (created) {
            sheet = wb.createSheet(sheetName);
        }
        DataFormatter formatter = new DataFormatter(Locale.US);
        int headerRow = sheet.getPhysicalNumberOfRows() == 0 ? 0 : sheet.getFirstRowNum();
        List<List<String>> all = new ArrayList<>();
        all.add(header);
        all.addAll(rows);
        for (int i = 0; i < all.size(); i++) {
            Row row = sheet.getRow(headerRow + i);
            if (row == null) row = sheet.createRow(headerRow + i);
            List<String> values = all.get(i);
            int last = Math.max(values.size(), row.getLastCellNum());
            for (int c = 0; c < last; c++) {
                String value = c < values.size() && values.get(c) != null ? values.get(c).trim() : "";
                Cell cell = row.getCell(c);
                if (cell != null && text(formatter, cell).equals(value)) {
                    continue;
                }
                if (value.isEmpty()) {
                    if (cell != null) row.removeCell(cell);
                    continue;
                }
                if (cell == null) cell = row.createCell(c);
                if (i > 0 && NUMBER.matcher(value).matches()) {
                    cell.setCellValue(Double.parseDouble(value));
                } else {
                    cell.setCellValue(value);
                }
            }
        }
        for (int r = sheet.getLastRowNum(); r >= headerRow + all.size(); r--) {
            Row row = sheet.getRow(r);
            if (row != null) sheet.removeRow(row);
        }
        if (created) {
            CellStyle bold = wb.createCellStyle();
            Font font = wb.createFont();
            font.setBold(true);
            bold.setFont(font);
            Row first = sheet.getRow(headerRow);
            for (int c = 0; c < header.size(); c++) {
                Cell cell = first.getCell(c);
                if (cell != null) cell.setCellStyle(bold);
                sheet.setColumnWidth(c, 30 * 256);
            }
            sheet.createFreezePane(0, 1);
        }
    }

    /**
     * Saves the members in the Teams sheet (A = Employee ID, B = full name, C = Group ID):
     * an employee already listed gets its Group ID updated, a new employee is added at the end.
     *
     * @return the file that was written
     * @throws IOException for example when Settings.xlsx is open in Excel
     */
    public static File saveTeamMembers(List<TeamMember> members) throws IOException {
        if (members.isEmpty()) {
            return editableFile();
        }
        return update(wb -> {
            Sheet sheet = wb.getSheet(TEAMS_SHEET);
            if (sheet == null) {
                sheet = wb.createSheet(TEAMS_SHEET);
                Row header = sheet.createRow(0);
                header.createCell(0).setCellValue("Employee ID");
                header.createCell(1).setCellValue("Employee Name");
                header.createCell(2).setCellValue("Grupo");
            }

            Map<String, Row> rowsByEmployee = new HashMap<>();
            DataFormatter formatter = new DataFormatter(Locale.US);
            for (Row row : sheet) {
                if (row.getRowNum() == 0) continue;
                Cell idCell = row.getCell(0);
                String id = idCell != null && idCell.getCellType() == CellType.NUMERIC
                        ? String.valueOf((long) idCell.getNumericCellValue())
                        : ReferenceData.normalizeEmployeeNumber(formatter.formatCellValue(idCell));
                if (!id.isEmpty()) {
                    rowsByEmployee.put(id, row); // the last row wins, like when reading the sheet
                }
            }

            int next = sheet.getLastRowNum() + 1;
            for (TeamMember member : members) {
                Row existing = rowsByEmployee.get(member.employeeNumber);
                if (existing != null) {
                    Cell groupCell = existing.getCell(2);
                    if (groupCell == null) {
                        groupCell = existing.createCell(2);
                    }
                    groupCell.setCellValue(member.groupId);
                    continue;
                }
                Row row = sheet.createRow(next++);
                rowsByEmployee.put(member.employeeNumber, row);
                try {
                    row.createCell(0).setCellValue(Long.parseLong(member.employeeNumber));
                } catch (NumberFormatException e) {
                    row.createCell(0).setCellValue(member.employeeNumber);
                }
                row.createCell(1).setCellValue(member.fullName == null ? "" : member.fullName);
                row.createCell(2).setCellValue(member.groupId);
            }
        });
    }
}
