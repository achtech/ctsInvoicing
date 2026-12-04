package invoicing.service.rate;

import invoicing.Helper.SheetColumns;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.FormulaEvaluator;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;

import java.io.File;
import java.io.IOException;
import java.text.Normalizer;
import java.util.ArrayList;
import java.util.List;
import java.util.Locale;

/**
 * Reads the Rate source rows from every input file: in each workbook it takes the first sheet
 * after "Ajustes" and keeps the rows accepted by {@link InputRowProcessor}.
 */
public class InputFilesReader {
    private static final String AJUSTES_SHEET = "ajustes";

    private final InputRowProcessor rowProcessor;
    private final List<InputRowProcessor.RateLine> lines = new ArrayList<>();
    private final List<String> sourceSheetNames = new ArrayList<>();
    private final List<FileTotal> fileTotals = new ArrayList<>();

    public InputFilesReader(InputRowProcessor rowProcessor) {
        this.rowProcessor = rowProcessor;
    }

    /**
     * Adds the rows of the sheet after "Ajustes" in this file.
     *
     * @return the name of the sheet that was read, or null if the file has no sheet after "Ajustes"
     */
    public String processFile(File file) throws IOException {
        try (Workbook wb = WorkbookFactory.create(file, null, true)) {
            Sheet sheet = findSheetAfterAjustes(wb);
            if (sheet == null) {
                return null;
            }
            rowProcessor.resetColumns();
            double computed = 0;
            for (Row row : sheet) {
                InputRowProcessor.RateLine line = rowProcessor.processRow(row);
                if (line != null) {
                    lines.add(line);
                    computed += line.getAmount();
                }
            }
            sourceSheetNames.add(sheet.getSheetName());
            fileTotals.add(new FileTotal(file.getName(), computed, findFacturacionClienteTotal(sheet)));
            return sheet.getSheetName();
        }
    }

    /** For one input file: the amount computed from its lines and the "Facturación Cliente" total written in it. */
    public static final class FileTotal {
        public final String fileName;
        /** Sum of rate × hours of the lines read from this file. */
        public final double computed;
        /** The Facturación Cliente value under the "Total" row of the sheet, or null when not found. */
        public final Double expected;

        FileTotal(String fileName, double computed, Double expected) {
            this.fileName = fileName;
            this.computed = computed;
            this.expected = expected;
        }
    }

    /**
     * The grand total of the sheet: the row whose column A is "Total" holds the column titles
     * (… "Facturación Cliente"); the first number below that title is the total.
     */
    static Double findFacturacionClienteTotal(Sheet sheet) {
        Row totalRow = null;
        for (Row row : sheet) {
            Cell a = row.getCell(0);
            if (a != null && a.getCellType() == CellType.STRING && "total".equals(normalize(a.getStringCellValue()))) {
                totalRow = row; // the last "Total" row is the grand total
            }
        }
        if (totalRow == null) {
            return null;
        }
        int column = -1;
        for (Cell cell : totalRow) {
            if (cell.getCellType() == CellType.STRING && "facturacion cliente".equals(normalize(cell.getStringCellValue()))) {
                column = cell.getColumnIndex();
            }
        }
        if (column < 0) {
            return null;
        }
        // The total is a formula; files exported by the invoicing system don't hold its result, so it is computed.
        FormulaEvaluator evaluator = sheet.getWorkbook().getCreationHelper().createFormulaEvaluator();
        for (int r = totalRow.getRowNum() + 1; r <= Math.min(sheet.getLastRowNum(), totalRow.getRowNum() + 6); r++) {
            Row row = sheet.getRow(r);
            Cell cell = row == null ? null : row.getCell(column);
            if (cell == null) {
                continue;
            }
            if (SheetColumns.isNumber(cell, evaluator)) {
                return SheetColumns.number(cell, evaluator);
            }
        }
        return null;
    }

    public List<FileTotal> getFileTotals() {
        return new ArrayList<>(fileTotals);
    }

    /** The first sheet after "Ajustes", or null when there is none. */
    public static Sheet findSheetAfterAjustes(Workbook wb) {
        for (int i = 0; i < wb.getNumberOfSheets() - 1; i++) {
            if (AJUSTES_SHEET.equals(normalize(wb.getSheetName(i)))) {
                return wb.getSheetAt(i + 1);
            }
        }
        return null;
    }

    private static String normalize(String value) {
        return Normalizer.normalize(value, Normalizer.Form.NFD)
                .replaceAll("\\p{M}+", "")
                .trim()
                .toLowerCase(Locale.ROOT);
    }

    public List<InputRowProcessor.RateLine> getLines() {
        return new ArrayList<>(lines);
    }

    public List<String> getSourceSheetNames() {
        return new ArrayList<>(sourceSheetNames);
    }
}
