package invoicing.Helper;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DataFormatter;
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
import java.util.HashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;

/**
 * Locates the Rates.xlsx reference workbook (sheets Rate, Teams, Projects) and saves Teams changes into it.
 *
 * The editable copy is src/main/resources/Rates.xlsx when the app runs from the project folder,
 * otherwise Rates.xlsx in the working directory (created from the copy bundled in the JAR on the first save).
 * When no editable copy exists, the bundled copy is read.
 */
public final class RatesFile {
    public static final String NAME = "Rates.xlsx";
    public static final String TEAMS_SHEET = "Teams";

    private RatesFile() {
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

    /** The editable Rates.xlsx (it may not exist yet). */
    public static File editableFile() {
        File projectCopy = new File("src" + File.separator + "main" + File.separator + "resources", NAME);
        if (projectCopy.isFile()) {
            return projectCopy;
        }
        return new File(NAME).getAbsoluteFile();
    }

    /** Opens the editable Rates.xlsx when it exists, otherwise the copy bundled in the JAR. */
    public static InputStream open() throws IOException {
        return new ByteArrayInputStream(readBytes());
    }

    /** Short description of where Rates.xlsx is read from, for logs. */
    public static String describeSource() {
        File file = editableFile();
        return file.isFile() ? file.getAbsolutePath() : NAME + " (bundled in the application)";
    }

    private static byte[] readBytes() throws IOException {
        File file = editableFile();
        if (file.isFile()) {
            return Files.readAllBytes(file.toPath());
        }
        try (InputStream is = RatesFile.class.getClassLoader().getResourceAsStream(NAME)) {
            if (is == null) {
                throw new IOException(NAME + " not found next to the application nor inside it");
            }
            return is.readAllBytes();
        }
    }

    /**
     * Saves the members in the Teams sheet (A = Employee ID, B = full name, C = Group ID):
     * an employee already listed gets its Group ID updated, a new employee is added at the end.
     *
     * @return the file that was written
     * @throws IOException for example when Rates.xlsx is open in Excel
     */
    public static File saveTeamMembers(List<TeamMember> members) throws IOException {
        File target = editableFile();
        if (members.isEmpty()) {
            return target;
        }

        byte[] content = readBytes();
        try (Workbook wb = new XSSFWorkbook(new ByteArrayInputStream(content))) {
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

            File parent = target.getAbsoluteFile().getParentFile();
            File temp = File.createTempFile("Rates", ".xlsx", parent);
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
}
