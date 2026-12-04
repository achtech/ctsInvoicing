package invoicing.service.month.impl;

import invoicing.Helper.BankHolidays;
import invoicing.Helper.EmployeeProjectReferenceData;
import invoicing.Helper.Helper;
import invoicing.Helper.MonthReportStyle;
import invoicing.Helper.SheetColumns;
import invoicing.service.month.ExcelWriter;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.CellValue;
import org.apache.poi.ss.usermodel.FormulaEvaluator;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.math.BigDecimal;
import java.time.YearMonth;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.stream.Collectors;

public class DefaultExcelWriter implements ExcelWriter {
    private final EmployeeProjectReferenceData referenceData;
    private final BankHolidays bankHolidays;

    public DefaultExcelWriter() throws Exception {
        referenceData = EmployeeProjectReferenceData.load();
        bankHolidays = new BankHolidays();
    }

    /** The sheet's month, in the year closest to today (sheet names carry no year). */
    private static YearMonth yearMonth(String englishSheetName) {
        int month = Helper.getMonthFromSheetName(englishSheetName);
        return YearMonth.of(BankHolidays.yearClosestToToday(month), month);
    }

    /** "January 2027", for the report title. */
    public static String monthLabel(String englishSheetName) {
        YearMonth ym = yearMonth(englishSheetName);
        return ym.getMonth().getDisplayName(java.time.format.TextStyle.FULL, java.util.Locale.US) + " " + ym.getYear();
    }

    /** Puts a blue "F" in every bank holiday cell of a person's row. */
    private void markHolidays(Row row, Set<Integer> holidayDays, int firstDayCol, int nbrDays, MonthReportStyle style) {
        for (int day : holidayDays) {
            if (day < 1 || day > nbrDays) {
                continue;
            }
            int col = firstDayCol + day - 1;
            Cell cell = row.getCell(col) != null ? row.getCell(col) : row.createCell(col);
            cell.setBlank();
            cell.setCellValue("F");
            cell.setCellStyle(style.day(MonthReportStyle.Day.HOLIDAY, false));
        }
    }

    @Override
    public Workbook createWorkbookWithSheets(List<String> monthNames) {
        Workbook workbook = new XSSFWorkbook();
        for (String monthName : monthNames) {
            workbook.createSheet("Service Hours Details " + monthName);
        }
        return workbook;
    }

    /**
     * Columns of the "Ajustes" sheet, found by their titles in the first row. The defaults are the positions in files
     * without the "Segmento de talento" column; newer files have it, which moves Cantidad, Tarifa and Facturación
     * one column to the right.
     */
    private static final class AjustesColumns {
        final int equipo;
        final int descripcion;
        final int fecha;
        final int cantidad;
        final int tarifaCliente;
        final int facturacionCliente;

        AjustesColumns(Sheet sheet) {
            Row header = sheet == null ? null : sheet.getRow(sheet.getFirstRowNum());
            equipo = column(header, 4, "Equipo");
            descripcion = column(header, 6, "Descripción");
            fecha = column(header, 7, "Fecha");
            cantidad = column(header, 12, "Cantidad");
            tarifaCliente = column(header, 15, "Tarifa cliente");
            facturacionCliente = column(header, 16, "Facturación cliente");
        }

        private static int column(Row header, int defaultColumn, String title) {
            int col = SheetColumns.find(header, title);
            return col >= 0 ? col : defaultColumn;
        }
    }

    private List<Row> getAdjustmentSheetData(Workbook inputWorkbook, String ajustesSheetName, String serviceTeam, int month) {
        Sheet inputSheet = inputWorkbook.getSheet(ajustesSheetName);
        List<Row> rows = new ArrayList<>();
        if (inputSheet == null) {
            return rows;
        }
        AjustesColumns cols = new AjustesColumns(inputSheet);
        for (Row inputRow : inputSheet) {
            if (inputRow.getRowNum() == 0) {
                continue;
            }
            Cell cellE = inputRow.getCell(cols.equipo);
            Cell cellH = inputRow.getCell(cols.fecha);
            if (cellE == null || cellH == null) {
                continue;
            }
            if (cellE.getCellType() != CellType.STRING || cellH.getCellType() != CellType.NUMERIC) {
                continue;
            }
            if (!cellE.getStringCellValue().equals(serviceTeam)) {
                continue;
            }
            if (cellH.getDateCellValue().getMonth() == (month - 1)) {
                rows.add(inputRow);
            }
        }
        return rows;
    }

    @Override
    public void copyServiceHoursSheetData(Workbook inputWorkbook, Workbook outputWorkbook, String serviceTeam,
                                          String invoicingSheetNameES, String invoicingSheetName, String ajustesSheetName, String facturacionSheetName) {
        Sheet inputSheet = inputWorkbook.getSheet(invoicingSheetNameES);
        Sheet outputSheet = outputWorkbook.getSheet(invoicingSheetName);
        if (inputSheet == null || outputSheet == null) {
            System.err.println("Skipping invoicing details sheet: input or output sheet not found.");
            return;
        }
        MonthReportStyle style = MonthReportStyle.of(outputWorkbook);
        int nbrDays = Helper.numberOfDays(invoicingSheetName);
        MonthReportStyle.setColumnWidths(outputSheet, nbrDays);
        int row = style.writeTitleAndLegend(outputSheet, 0, monthLabel(invoicingSheetName));
        writeProjectBlock(inputWorkbook, outputSheet, row, serviceTeam, invoicingSheetNameES, invoicingSheetName,
                ajustesSheetName, facturacionSheetName);
        // One project per sheet: keep the names and the day headers in view (band, header and weekday rows).
        outputSheet.createFreezePane(4, row + 3);
    }

    @Override
    public int copyServiceHoursToConsolidatedSheet(
            Workbook inputWorkbook,
            Sheet consolidatedSheet,
            int startRow,
            String serviceTeam,
            String invoicingSheetNameES,
            String invoicingSheetNameEN,
            String ajustesSheetName,
            String facturacionSheetName
    ) {
        if (inputWorkbook.getSheet(invoicingSheetNameES) == null) {
            System.err.println("Skipping consolidated sheet: input sheet not found: " + invoicingSheetNameES);
            return startRow;
        }
        int nbrDays = Helper.numberOfDays(invoicingSheetNameEN);
        int row = startRow;
        if (row == 0) {
            MonthReportStyle.setColumnWidths(consolidatedSheet, nbrDays);
            row = MonthReportStyle.of(consolidatedSheet.getWorkbook())
                    .writeTitleAndLegend(consolidatedSheet, 0, monthLabel(invoicingSheetNameEN));
            consolidatedSheet.createFreezePane(4, 0);
        }
        row = writeProjectBlock(inputWorkbook, consolidatedSheet, row, serviceTeam, invoicingSheetNameES,
                invoicingSheetNameEN, ajustesSheetName, facturacionSheetName);
        consolidatedSheet.createRow(row++);
        return row;
    }

    /**
     * Writes one project: band, headers, a row per person and per adjustment, and the total row.
     * Returns the row after the total row.
     */
    private int writeProjectBlock(Workbook inputWorkbook, Sheet sheet, int startRow, String serviceTeam,
                                  String invoicingSheetNameES, String invoicingSheetNameEN,
                                  String ajustesSheetName, String facturacionSheetName) {
        Sheet inputSheet = inputWorkbook.getSheet(invoicingSheetNameES);
        MonthReportStyle style = MonthReportStyle.of(sheet.getWorkbook());
        YearMonth yearMonth = yearMonth(invoicingSheetNameEN);
        Set<Integer> holidays = bankHolidays.daysOff(yearMonth);

        int nbrDays = Helper.numberOfDays(invoicingSheetNameEN);
        int firstDayCol = 4;
        int hoursCol = firstDayCol + nbrDays;
        int costCol = hoursCol + 1;
        int rowIdx = startRow;

        Row band = style.writeBand(sheet, rowIdx++, serviceTeam, hoursCol, costCol);
        rowIdx = style.writeHeaders(sheet, rowIdx, yearMonth, nbrDays);

        Map<BigDecimal, List<Row>> allData = getAllData(inputSheet);
        Map<BigDecimal, List<Row>> teamData = filterRowsByServiceTeam(allData, serviceTeam);
        Map<BigDecimal, Row> mergedData = transformRows(inputWorkbook, facturacionSheetName, teamData);
        List<Integer> dataRowIndices = new ArrayList<>();

        for (Map.Entry<BigDecimal, Row> entry : mergedData.entrySet()) {
            boolean zebra = dataRowIndices.size() % 2 == 1;
            Row outRow = sheet.createRow(rowIdx);
            outRow.setHeightInPoints(18f);
            dataRowIndices.add(rowIdx++);
            writeDataRow(outRow, entry.getValue(), style, zebra, yearMonth, hoursCol, nbrDays, firstDayCol, costCol);
            markHolidays(outRow, holidays, firstDayCol, nbrDays, style);
        }

        int month = yearMonth.getMonthValue();
        AjustesColumns ajustes = new AjustesColumns(inputWorkbook.getSheet(ajustesSheetName));
        FormulaEvaluator inputEvaluator = inputWorkbook.getCreationHelper().createFormulaEvaluator();
        for (Row adjRow : getAdjustmentSheetData(inputWorkbook, ajustesSheetName, serviceTeam, month)) {
            boolean zebra = dataRowIndices.size() % 2 == 1;
            Row outRow = sheet.createRow(rowIdx);
            outRow.setHeightInPoints(18f);
            dataRowIndices.add(rowIdx++);

            outRow.createCell(0).setCellStyle(style.center(zebra));
            Cell descCell = outRow.createCell(1);
            Cell srcDesc = adjRow.getCell(ajustes.descripcion);
            descCell.setCellValue(srcDesc != null ? srcDesc.toString().trim() : "");
            descCell.setCellStyle(style.text(zebra));
            outRow.createCell(2).setCellStyle(style.category(zebra));

            BigDecimal workingHours = BigDecimal.valueOf(SheetColumns.number(adjRow.getCell(ajustes.cantidad), inputEvaluator));
            BigDecimal hourlyRate = BigDecimal.valueOf(SheetColumns.number(adjRow.getCell(ajustes.tarifaCliente), inputEvaluator));
            BigDecimal adjustmentCost = BigDecimal.valueOf(SheetColumns.number(adjRow.getCell(ajustes.facturacionCliente), inputEvaluator));
            BigDecimal computedHours = workingHours;
            if (workingHours.compareTo(BigDecimal.ZERO) == 0 && adjustmentCost.compareTo(BigDecimal.ZERO) != 0) {
                computedHours = hourlyRate.compareTo(BigDecimal.ZERO) == 0
                        ? adjustmentCost
                        : adjustmentCost.divide(hourlyRate, 10, java.math.RoundingMode.HALF_UP);
            }

            Cell rateCell = outRow.createCell(3);
            if (hourlyRate.compareTo(BigDecimal.ZERO) != 0) {
                rateCell.setCellValue(Helper.round(hourlyRate.doubleValue()));
            }
            rateCell.setCellStyle(style.currency(zebra));

            for (int day = 1; day <= nbrDays; day++) {
                outRow.createCell(firstDayCol + day - 1)
                        .setCellStyle(style.dayFor("", MonthReportStyle.isWeekend(yearMonth, day), zebra));
            }
            markHolidays(outRow, holidays, firstDayCol, nbrDays, style);

            Cell hoursCell = outRow.createCell(hoursCol);
            hoursCell.setCellValue(Helper.round(computedHours.doubleValue()));
            hoursCell.setCellStyle(style.center(zebra));

            Cell costCell = outRow.createCell(costCol);
            if (workingHours.compareTo(BigDecimal.ZERO) == 0) {
                costCell.setCellValue(Helper.round(adjustmentCost.doubleValue()));
            } else {
                costCell.setCellValue(Helper.round(workingHours.multiply(hourlyRate).doubleValue()));
            }
            costCell.setCellStyle(style.currency(zebra));
        }

        Row totalRow = sheet.createRow(rowIdx);
        totalRow.setHeightInPoints(20f);
        for (int c = 0; c < hoursCol - 2; c++) {
            totalRow.createCell(c).setCellStyle(style.totalBlank());
        }
        Cell totalLabel = totalRow.createCell(hoursCol - 2);
        totalLabel.setCellValue("Total");
        totalLabel.setCellStyle(style.totalLabel());
        totalRow.createCell(hoursCol - 1).setCellStyle(style.totalLabel());
        sheet.addMergedRegion(new CellRangeAddress(rowIdx, rowIdx, hoursCol - 2, hoursCol - 1));

        String hoursLetter = Helper.getColumnLetter(hoursCol);
        String costLetter = Helper.getColumnLetter(costCol);
        Cell totalHours = totalRow.createCell(hoursCol);
        totalHours.setCellFormula(buildSumFormula(hoursLetter, dataRowIndices));
        totalHours.setCellStyle(style.totalNumber());
        Cell totalCost = totalRow.createCell(costCol);
        totalCost.setCellFormula(buildSumFormula(costLetter, dataRowIndices));
        totalCost.setCellStyle(style.totalCurrency());

        // The band repeats the project's totals on the right.
        band.getCell(hoursCol).setCellFormula(hoursLetter + (rowIdx + 1));
        band.getCell(costCol).setCellFormula(costLetter + (rowIdx + 1));

        return rowIdx + 1;
    }

    private String buildSumFormula(String columnLetter, List<Integer> rowIndices) {
        if (rowIndices.isEmpty()) {
            return "0";
        }
        StringBuilder formula = new StringBuilder("SUM(");
        for (int i = 0; i < rowIndices.size(); i++) {
            formula.append(columnLetter).append(rowIndices.get(i) + 1);
            if (i < rowIndices.size() - 1) {
                formula.append(",");
            }
        }
        formula.append(")");
        return formula.toString();
    }

    private void writeDataRow(Row outputRow, Row sourceRow, MonthReportStyle style, boolean zebra, YearMonth yearMonth,
                              int transformedHoursCol, int nbrDays, int firstDayCol, int costCol) {
        int hoursCol = firstDayCol + nbrDays;
        Cell emplCell = outputRow.createCell(0);
        Cell srcEmp = sourceRow.getCell(0);
        if (srcEmp != null && srcEmp.getCellType() == CellType.NUMERIC) {
            emplCell.setCellValue(srcEmp.getNumericCellValue());
        }
        emplCell.setCellStyle(style.center(zebra));

        Cell personCell = outputRow.createCell(1);
        personCell.setCellValue(sourceRow.getCell(1) != null ? sourceRow.getCell(1).toString() : "");
        personCell.setCellStyle(style.text(zebra));

        Cell categoryCell = outputRow.createCell(2);
        categoryCell.setCellValue(sourceRow.getCell(2) != null ? sourceRow.getCell(2).toString() : "");
        categoryCell.setCellStyle(style.category(zebra));

        double rate = getNumericCellValue(sourceRow.getCell(3));
        Cell rateCell = outputRow.createCell(3);
        if (rate != 0) {
            rateCell.setCellValue(Helper.round(rate));
        }
        rateCell.setCellStyle(style.currency(zebra));

        for (int day = 1; day <= nbrDays; day++) {
            Cell target = outputRow.createCell(firstDayCol + day - 1);
            writeDayCell(target, sourceRow.getCell(4 + day - 1), style, zebra, MonthReportStyle.isWeekend(yearMonth, day));
        }

        double hours = getWorkingHoursFromTransformedRow(sourceRow, transformedHoursCol, nbrDays);
        Cell hoursCell = outputRow.createCell(hoursCol);
        hoursCell.setCellValue(hours);
        hoursCell.setCellStyle(style.center(zebra));

        Cell costCell = outputRow.createCell(costCol);
        costCell.setCellValue(getCostFromTransformedRow(sourceRow, transformedHoursCol + 1, rate, hours));
        costCell.setCellStyle(style.currency(zebra));
    }

    /** Copies a day: hours as a number, or a letter (F, V, S, A) with its colour; weekends are grey. */
    private void writeDayCell(Cell target, Cell source, MonthReportStyle style, boolean zebra, boolean weekend) {
        String text = "";
        if (source != null) {
            CellType type = source.getCellType();
            if (type == CellType.FORMULA) {
                CellValue evaluated = source.getSheet().getWorkbook().getCreationHelper().createFormulaEvaluator().evaluate(source);
                if (evaluated != null && evaluated.getCellType() == CellType.NUMERIC) {
                    target.setCellValue(Helper.round(evaluated.getNumberValue()));
                    target.setCellStyle(style.dayFor("", weekend, zebra));
                    return;
                }
                text = evaluated != null && evaluated.getCellType() == CellType.STRING ? evaluated.getStringValue() : "";
            } else if (type == CellType.NUMERIC) {
                target.setCellValue(source.getNumericCellValue());
                target.setCellStyle(style.dayFor("", weekend, zebra));
                return;
            } else if (type != CellType.BLANK) {
                text = source.toString();
            }
        }
        String trimmed = text.trim();
        if (isNumericText(trimmed)) {
            target.setCellValue(Double.parseDouble(trimmed));
        } else if (!trimmed.isEmpty() && "FVSA".contains(trimmed.toUpperCase()) && trimmed.length() == 1) {
            target.setCellValue(trimmed.toUpperCase());
        }
        target.setCellStyle(style.dayFor(trimmed, weekend, zebra));
    }

    private boolean isAdjustmentLike(Row sourceRow) {
        Cell employeeCell = sourceRow.getCell(0);
        Cell categoryCell = sourceRow.getCell(2);
        boolean hasEmployeeId = employeeCell != null && employeeCell.getCellType() == CellType.NUMERIC;
        boolean hasCategory = categoryCell != null && !categoryCell.toString().trim().isEmpty();
        return !hasEmployeeId && !hasCategory;
    }

    private boolean isNumericText(String value) {
        try {
            Double.parseDouble(value);
            return true;
        } catch (NumberFormatException ex) {
            return false;
        }
    }

    private void writeCompactDataRow(
            Row outputRow,
            Row sourceRow,
            CellStyle leftStyle,
            CellStyle centerStyle,
            CellStyle currencyStyle,
            int transformedHoursCol,
            int transformedCostCol,
            int nbrDaysInThisMonth
    ) {
        Cell emplCell = outputRow.createCell(0);
        Cell srcEmp = sourceRow.getCell(0);
        if (srcEmp != null && srcEmp.getCellType() == CellType.NUMERIC) {
            emplCell.setCellValue(srcEmp.getNumericCellValue());
        }
        emplCell.setCellStyle(centerStyle);

        Cell personCell = outputRow.createCell(1);
        personCell.setCellValue(sourceRow.getCell(1) != null ? sourceRow.getCell(1).toString() : "");
        personCell.setCellStyle(leftStyle);

        Cell categoryCell = outputRow.createCell(2);
        categoryCell.setCellValue(sourceRow.getCell(2) != null ? sourceRow.getCell(2).toString() : "");
        categoryCell.setCellStyle(leftStyle);

        double rate = getNumericCellValue(sourceRow.getCell(3));
        Cell rateCell = outputRow.createCell(3);
        if (rate != 0) {
            rateCell.setCellValue(Helper.round(rate));
        } else {
            rateCell.setCellValue("");
        }
        rateCell.setCellStyle(currencyStyle);

        double hours = getWorkingHoursFromTransformedRow(sourceRow, transformedHoursCol, nbrDaysInThisMonth);
        Cell hoursCell = outputRow.createCell(4);
        hoursCell.setCellValue(hours);
        hoursCell.setCellStyle(centerStyle);

        Cell costCell = outputRow.createCell(5);
        costCell.setCellValue(getCostFromTransformedRow(sourceRow, transformedCostCol, rate, hours));
        costCell.setCellStyle(currencyStyle);
    }

    private double getWorkingHoursFromTransformedRow(Row row, int transformedHoursCol, int nbrDaysInThisMonth) {
        double explicitHours = getNumericCellValue(row.getCell(transformedHoursCol));
        if (explicitHours != 0) {
            return Helper.round(explicitHours);
        }

        double summedHours = 0;
        FormulaEvaluator evaluator = srcDayCellEvaluator(row);
        for (int col = 4; col < 4 + nbrDaysInThisMonth; col++) {
            Cell cell = row.getCell(col);
            if (cell == null) {
                continue;
            }
            if (cell.getCellType() == CellType.NUMERIC) {
                summedHours += cell.getNumericCellValue();
            } else if (cell.getCellType() == CellType.FORMULA) {
                CellValue evaluated = evaluator.evaluate(cell);
                if (evaluated != null && evaluated.getCellType() == CellType.NUMERIC) {
                    summedHours += evaluated.getNumberValue();
                }
            }
        }
        return Helper.round(summedHours);
    }

    private double getCostFromTransformedRow(Row row, int transformedCostCol, double rate, double hours) {
        double explicitCost = getNumericCellValue(row.getCell(transformedCostCol));
        if (explicitCost != 0) {
            return Helper.round(explicitCost);
        }
        return Helper.round(rate * hours);
    }

    private FormulaEvaluator srcDayCellEvaluator(Row srcRow) {
        return srcRow.getSheet().getWorkbook().getCreationHelper().createFormulaEvaluator();
    }

    private double getNumericCellValue(Cell cell) {
        if (cell == null) {
            return 0;
        }
        if (cell.getCellType() == CellType.NUMERIC) {
            return cell.getNumericCellValue();
        }
        if (cell.getCellType() == CellType.FORMULA) {
            FormulaEvaluator evaluator = cell.getSheet().getWorkbook().getCreationHelper().createFormulaEvaluator();
            CellValue evaluated = evaluator.evaluate(cell);
            if (evaluated != null && evaluated.getCellType() == CellType.NUMERIC) {
                return evaluated.getNumberValue();
            }
        }
        return 0;
    }

    private Map<BigDecimal, List<Row>> getAllData(Sheet inputSheet) {
        Map<BigDecimal, List<Row>> maps = new HashMap<>();
        BigDecimal lastId = null;

        for (Row row : inputSheet) {
            Cell empIdCell = row.getCell(0);
            Cell empNameCell = row.getCell(1);

            if (empIdCell != null && empNameCell != null) {
                lastId = BigDecimal.valueOf(empIdCell.getNumericCellValue());
                List<Row> list = new ArrayList<>();
                list.add(row);
                maps.put(lastId, list);
            } else if (!Helper.isRowEmpty(row) && lastId != null) {
                List<Row> list = maps.get(lastId);
                if (list != null) {
                    list.add(row);
                }
            }
        }
        return maps;
    }

    private static Map<BigDecimal, List<Row>> filterRowsByServiceTeam(Map<BigDecimal, List<Row>> inputMap, String serviceTeam) {
        Map<BigDecimal, List<Row>> filteredMap = new HashMap<>();

        for (Map.Entry<BigDecimal, List<Row>> entry : inputMap.entrySet()) {
            BigDecimal key = entry.getKey();
            List<Row> rows = entry.getValue();

            List<Row> filteredRows = rows.stream().filter(row -> {
                Cell secondCell = row.getCell(1);
                boolean isFirstRow = rows.indexOf(row) == 0;
                boolean isSecondCellEmptyOrMatches = secondCell == null || secondCell.getCellType() == CellType.BLANK
                        || (secondCell.getCellType() == CellType.STRING
                        && secondCell.getStringCellValue().contains(serviceTeam));
                return isFirstRow || isSecondCellEmptyOrMatches;
            }).collect(Collectors.toList());

            if (!filteredRows.isEmpty()) {
                filteredMap.put(key, filteredRows);
            }
        }
        return filteredMap;
    }

    private Map<BigDecimal, Row> transformRows(Workbook inputWorkbook, String sheetNameEs, Map<BigDecimal, List<Row>> inputMap) {
        Map<BigDecimal, Row> resultMap = new HashMap<>();

        for (Map.Entry<BigDecimal, List<Row>> entry : inputMap.entrySet()) {
            BigDecimal key = entry.getKey();
            List<Row> rows = entry.getValue();

            if (rows == null || rows.isEmpty()) {
                continue;
            }

            Workbook workbook = new XSSFWorkbook();
            Row newRow = workbook.createSheet().createRow(0);

            Cell firstCell = rows.get(0).getCell(0);
            newRow.createCell(0).setCellValue(firstCell != null ? firstCell.getNumericCellValue() : 0);

            if (rows.get(0).getCell(1) != null) {
                newRow.createCell(1).setCellValue(rows.get(0).getCell(1).getStringCellValue());
            }

            if (rows.size() > 1 && rows.get(1) != null && rows.get(1).getCell(1) != null) {
                newRow.createCell(2).setCellValue(referenceData.findCategory(firstCell));
            }

            CellStyle currencyStyle = Helper.getCurrencyStyle(workbook);
            if (rows.size() > 1 && rows.get(1).getCell(1) != null) {
                Cell secondCellSecond = rows.get(1).getCell(1);
                BigDecimal input = BigDecimal.valueOf(Helper.getRates(secondCellSecond.getStringCellValue()));
                String description = rows.get(0).getCell(1) != null
                        && CellType.STRING.equals(rows.get(0).getCell(1).getCellType())
                        && !rows.get(0).getCell(1).getStringCellValue().isEmpty()
                        ? rows.get(0).getCell(1).getStringCellValue() : "";
                Cell thirdCell = newRow.createCell(3);

                if (!description.isEmpty()) {
                    // "Tarifa Cliente" of this person in the Facturación sheet (column G in older files, H in newer
                    // ones); the rate written in the Horas servicio line when the person is not found there.
                    int tarifaCol = SheetColumns.find(inputWorkbook.getSheet(sheetNameEs), 6, "Tarifa Cliente");
                    BigDecimal exactRate = getExactValueFromSheet(inputWorkbook, sheetNameEs, description, tarifaCol);
                    if (exactRate.compareTo(BigDecimal.ZERO) == 0) {
                        exactRate = input;
                    }
                    thirdCell.setCellValue(Helper.round(exactRate.doubleValue()));
                }
                thirdCell.setCellStyle(currencyStyle);
            }

            if (rows.size() > 1) {
                Row teamServiceRow = rows.get(1);
                Row vacationRow = rows.size() > 2 ? rows.get(2) : null;
                for (int i = 4; i < teamServiceRow.getLastCellNum() + 4; i++) {
                    Cell hoursCell = teamServiceRow.getCell(i - 2);
                    Cell vacationsCell = vacationRow != null ? vacationRow.getCell(i - 2) : null;
                    Cell outputCell = newRow.createCell(i);

                    if (hoursCell != null && hoursCell.getCellType() != CellType.BLANK) {
                        switch (hoursCell.getCellType()) {
                            case NUMERIC:
                                outputCell.setCellValue(hoursCell.getNumericCellValue());
                                break;
                            case FORMULA:
                                Workbook w = teamServiceRow.getSheet().getWorkbook();
                                FormulaEvaluator evaluator = w.getCreationHelper().createFormulaEvaluator();
                                CellValue cellValue = evaluator.evaluate(hoursCell);
                                BigDecimal numericValue = BigDecimal.valueOf(cellValue.getNumberValue());
                                outputCell.setCellValue(Helper.round(numericValue.doubleValue()));
                                break;
                            default:
                                outputCell.setCellValue(hoursCell.getStringCellValue());
                                break;
                        }
                    }

                    if ((outputCell.getCellType() == CellType.BLANK)
                            || (outputCell.getCellType() == CellType.STRING && outputCell.getStringCellValue().isEmpty())) {
                        if (vacationsCell != null) {
                            switch (vacationsCell.getCellType()) {
                                case NUMERIC:
                                    outputCell.setCellValue(vacationsCell.getNumericCellValue());
                                    break;
                                case STRING:
                                    outputCell.setCellValue(!vacationsCell.getStringCellValue().isEmpty()
                                            ? vacationsCell.getStringCellValue() : "");
                                    break;
                                default:
                                    break;
                            }
                        }
                    }
                }
            }

            if (newRow.getCell(2) != null) {
                resultMap.put(key, newRow);
            }
        }

        return resultMap;
    }

    public BigDecimal getTotalServiceTeam(Workbook inputWorkbook, String serviceTeam, String sheetName) {
        Sheet sheet = inputWorkbook.getSheet(sheetName);
        FormulaEvaluator evaluator = inputWorkbook.getCreationHelper().createFormulaEvaluator();
        if (sheet == null) {
            return BigDecimal.ZERO;
        }

        BigDecimal total = BigDecimal.ZERO;
        boolean inProjectBlock = false;
        String projectBlock = "";
        for (Row row : sheet) {
            Cell projectCell = row.getCell(1);
            Cell cell0 = row.getCell(0);
            projectBlock = cell0 != null && CellType.STRING.equals(cell0.getCellType())
                    && cell0.getStringCellValue() != null && !cell0.getStringCellValue().isEmpty()
                    && cell0.getStringCellValue().equals("NÃºmero Empleado")
                    ? projectCell.getStringCellValue() : projectBlock;
            Cell totalCell = row.getCell(7);
            String project = projectCell != null ? (projectCell.getStringCellValue() != null ? projectCell.getStringCellValue().trim() : "") : "";
            BigDecimal val = totalCell != null ? BigDecimal.valueOf(evaluator.evaluate(totalCell).getNumberValue()) : BigDecimal.ZERO;
            if (project.isEmpty() && val.compareTo(BigDecimal.ZERO) != 0 && projectBlock.contains(serviceTeam)) {
                total = val;
                break;
            }
            if (projectCell != null && projectCell.getCellType() == CellType.STRING) {
                String cellValue = projectCell.getStringCellValue().trim();
                if (cellValue.contains(serviceTeam)) {
                    inProjectBlock = true;
                } else if (inProjectBlock && !cellValue.isEmpty()) {
                    inProjectBlock = false;
                }
            }
        }
        return total;
    }

    public BigDecimal getExactValueFromSheet(Workbook inputWorkbook, String sheetName, String rowDescription, int column) {
        Sheet sheet = inputWorkbook.getSheet(sheetName);
        if (sheet == null) {
            return BigDecimal.ZERO;
        }

        BigDecimal exactValue = BigDecimal.ZERO;
        for (Row row : sheet) {
            Cell cellDescription = row.getCell(1);
            if (cellDescription != null && CellType.STRING.equals(cellDescription.getCellType())
                    && cellDescription.getStringCellValue() != null
                    && !cellDescription.getStringCellValue().isEmpty()
                    && cellDescription.getStringCellValue().equals(rowDescription)) {
                Cell cellValue = row.getCell(column);
                if (cellValue != null && cellValue.getCellType() == CellType.NUMERIC) {
                    exactValue = BigDecimal.valueOf(cellValue.getNumericCellValue());
                }
            }
        }
        return exactValue;
    }
}
