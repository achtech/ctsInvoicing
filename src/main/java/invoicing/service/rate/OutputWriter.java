package invoicing.service.rate;

import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.WorkbookUtil;

import java.math.BigDecimal;
import java.util.ArrayList;
import java.util.Comparator;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

/**
 * Writes the Rate report: one row per rate with
 * Cliente | Proyecto | Grupo | Rate (NO TOCAR) | Horas | Facturacion EUR (NO TOCAR).
 */
public class OutputWriter {
    public static final String TOOLS_GROUP = "Tools";

    private static final String[] HEADERS = {
            "Cliente", "Proyecto", "Grupo", "Rate (NO TOCAR)", "Horas", "Facturacion EUR (NO TOCAR)"
    };

    private final String cliente;
    private final String proyecto;
    private final List<BigDecimal> unmatchedRates = new ArrayList<>();
    private int rowCount;
    private double totalAmount;

    public OutputWriter(String cliente, String proyecto) {
        this.cliente = cliente == null ? "" : cliente.trim();
        this.proyecto = proyecto == null ? "" : proyecto.trim();
    }

    public void writeSheet(Workbook wb, String sheetName, List<InputRowProcessor.RateLine> lines) {
        // One report row per (Group ID, rate); lines must already have their group (see GroupAssigner).
        Map<String, ReportRow> byGroupAndRate = new LinkedHashMap<>();
        for (InputRowProcessor.RateLine line : lines) {
            String key = line.getGroupId() + "|" + line.getRate().toPlainString();
            byGroupAndRate.computeIfAbsent(key, k -> new ReportRow(line.getGroupId(), line.getRate())).hours += line.getHours();
        }

        List<ReportRow> rows = new ArrayList<>(byGroupAndRate.values());
        unmatchedRates.clear();
        rowCount = rows.size();
        totalAmount = 0;
        for (ReportRow r : rows) {
            if (r.group.isEmpty()) {
                unmatchedRates.add(r.rate);
            }
            totalAmount += r.rate.doubleValue() * r.hours;
        }
        // Known groups first (alphabetical), then rates without a group.
        rows.sort(Comparator.comparing((ReportRow r) -> r.group.isEmpty())
                .thenComparing(r -> r.group)
                .thenComparing(r -> r.rate));

        Sheet sheet = wb.createSheet(WorkbookUtil.createSafeSheetName(sheetName));
        Styles styles = new Styles(wb);

        Row header = sheet.createRow(0);
        for (int c = 0; c < HEADERS.length; c++) {
            Cell cell = header.createCell(c);
            cell.setCellValue(HEADERS[c]);
            cell.setCellStyle(c == 2 || c == 4 ? styles.headerHighlight : styles.header);
        }

        int rowIndex = 1;
        for (ReportRow r : rows) {
            Row row = sheet.createRow(rowIndex);
            int excelRow = rowIndex + 1;
            setText(row, 0, cliente, styles.text);
            setText(row, 1, proyecto, styles.text);
            setText(row, 2, r.group, styles.groupHighlight);

            Cell rateCell = row.createCell(3);
            rateCell.setCellValue(r.rate.doubleValue());
            rateCell.setCellStyle(styles.number);

            Cell hoursCell = row.createCell(4);
            hoursCell.setCellValue(r.hours);
            hoursCell.setCellStyle(styles.numberHighlight);

            Cell amountCell = row.createCell(5);
            amountCell.setCellFormula("D" + excelRow + "*E" + excelRow);
            amountCell.setCellStyle(styles.number);
            rowIndex++;
        }

        // Total row: sum of Horas and of Facturacion EUR (kept out of the auto-filter range).
        int lastDataRow = rowIndex; // 1-based Excel row of the last data row
        Row total = sheet.createRow(rowIndex);
        for (int c = 0; c < HEADERS.length; c++) {
            total.createCell(c).setCellStyle(styles.totalLabel);
        }
        total.getCell(0).setCellValue("Total");
        Cell totalHours = total.getCell(4);
        Cell totalAmount = total.getCell(5);
        if (rows.isEmpty()) {
            totalHours.setCellValue(0);
            totalAmount.setCellValue(0);
        } else {
            totalHours.setCellFormula("SUM(E2:E" + lastDataRow + ")");
            totalAmount.setCellFormula("SUM(F2:F" + lastDataRow + ")");
        }
        totalHours.setCellStyle(styles.totalNumber);
        totalAmount.setCellStyle(styles.totalNumber);

        sheet.setAutoFilter(new CellRangeAddress(0, Math.max(0, rowIndex - 1), 0, HEADERS.length - 1));
        sheet.createFreezePane(0, 1);
        int[] widths = {14, 20, 18, 18, 14, 28};
        for (int c = 0; c < widths.length; c++) {
            sheet.setColumnWidth(c, widths[c] * 256);
        }
        wb.setForceFormulaRecalculation(true);
    }

    /** Number of report rows (Group ID + rate) in the last written sheet. */
    public int getRowCount() {
        return rowCount;
    }

    /** Sum of Rate × Horas over the last written sheet. */
    public double getTotalAmount() {
        return totalAmount;
    }

    /** Rates of the last written sheet whose lines got no Group ID. */
    public List<BigDecimal> getUnmatchedRates() {
        return new ArrayList<>(unmatchedRates);
    }

    private static void setText(Row row, int col, String value, CellStyle style) {
        Cell cell = row.createCell(col);
        cell.setCellValue(value);
        cell.setCellStyle(style);
    }

    private static final class ReportRow {
        final String group;
        final BigDecimal rate;
        double hours;

        ReportRow(String group, BigDecimal rate) {
            this.group = group;
            this.rate = rate;
        }
    }

    private static final class Styles {
        final CellStyle header;
        final CellStyle headerHighlight;
        final CellStyle text;
        final CellStyle groupHighlight;
        final CellStyle number;
        final CellStyle numberHighlight;
        final CellStyle totalLabel;
        final CellStyle totalNumber;

        Styles(Workbook wb) {
            Font bold = wb.createFont();
            bold.setBold(true);
            short numberFormat = wb.createDataFormat().getFormat("#,##0.00");

            header = bordered(wb);
            header.setFont(bold);
            header.setFillForegroundColor(IndexedColors.GREY_25_PERCENT.getIndex());
            header.setFillPattern(FillPatternType.SOLID_FOREGROUND);

            headerHighlight = bordered(wb);
            headerHighlight.cloneStyleFrom(header);
            headerHighlight.setFillForegroundColor(IndexedColors.YELLOW.getIndex());

            text = bordered(wb);

            groupHighlight = bordered(wb);
            groupHighlight.setAlignment(HorizontalAlignment.CENTER);
            groupHighlight.setFillForegroundColor(IndexedColors.YELLOW.getIndex());
            groupHighlight.setFillPattern(FillPatternType.SOLID_FOREGROUND);

            number = bordered(wb);
            number.setDataFormat(numberFormat);

            numberHighlight = bordered(wb);
            numberHighlight.cloneStyleFrom(number);
            numberHighlight.setFillForegroundColor(IndexedColors.YELLOW.getIndex());
            numberHighlight.setFillPattern(FillPatternType.SOLID_FOREGROUND);

            totalLabel = bordered(wb);
            totalLabel.cloneStyleFrom(header);

            totalNumber = bordered(wb);
            totalNumber.cloneStyleFrom(header);
            totalNumber.setDataFormat(numberFormat);
        }

        private static CellStyle bordered(Workbook wb) {
            CellStyle style = wb.createCellStyle();
            style.setBorderTop(BorderStyle.THIN);
            style.setBorderBottom(BorderStyle.THIN);
            style.setBorderLeft(BorderStyle.THIN);
            style.setBorderRight(BorderStyle.THIN);
            return style;
        }
    }
}
