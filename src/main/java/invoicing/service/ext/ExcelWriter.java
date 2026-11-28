package invoicing.service.ext;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import invoicing.Helper.Helper;
import invoicing.entities.ServiceTeam;

import java.io.File;
import java.io.FileOutputStream;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.util.List;

public class ExcelWriter {

    public void write(List<ServiceTeam> items, File targetFolder) throws Exception {
        Workbook workbook = new XSSFWorkbook();
        LocalDate today = LocalDate.now();
        String sheetName = today.format(DateTimeFormatter.ofPattern("MMMM yyyy"));
        writeSheet(workbook, sheetName, items);

        java.time.LocalDateTime now = java.time.LocalDateTime.now();
        java.time.format.DateTimeFormatter monthFormatter = java.time.format.DateTimeFormatter.ofPattern("MMMM");
        String currentMonthStr = now.format(monthFormatter);
        File file = new File(targetFolder, "ForeCast IT "+currentMonthStr+".xlsx");
        FileOutputStream fos = new FileOutputStream(file);
        workbook.write(fos);
        fos.close();
        workbook.close();
    }

    public void writeSheet(Workbook workbook, String sheetName, List<ServiceTeam> items) {
        Sheet sheet = workbook.createSheet(sheetName);
        CellStyle bodyStyle = getBodyStyle(workbook);
        CellStyle headerStyle = getHeaderStyle(workbook);
        CellStyle currencyStyle = getCurrencyStyle(workbook);
        CellStyle totalEurStyle = getBoldCurrencyStyle(workbook);
        CellStyle practiceStyle = getCenteredStyle(workbook, null);
        CellStyle fteStyle = getCenteredStyle(workbook, new java.awt.Color(226, 239, 218));

        // -----------------------------------------------------
        // HEADER CREATION
        // -----------------------------------------------------
        Row header = sheet.createRow(0);
        Cell c1 =header.createCell(0);c1.setCellValue("Project Client");c1.setCellStyle(headerStyle);
        Cell c2 =header.createCell(1);c2.setCellValue("Project EXT");c2.setCellStyle(headerStyle);
        Cell c3 =header.createCell(2);c3.setCellValue("Descr EXT");c3.setCellStyle(headerStyle);
        Cell c4 =header.createCell(3);c4.setCellValue("Total EUR");c4.setCellStyle(headerStyle);
        Cell c5 =header.createCell(4);c5.setCellValue("Practice");c5.setCellStyle(headerStyle);
        Cell c6 =header.createCell(5);c6.setCellValue("FTE");c6.setCellStyle(headerStyle);

        // -----------------------------------------------------
        // WRITE ROW DATA
        // -----------------------------------------------------
        for (int i = 0; i < items.size(); i++) {
            ServiceTeam st = items.get(i);
            Row row = sheet.createRow(i + 1);
            Cell c10 = row.createCell(0);c10.setCellValue(st.getProjectName());c10.setCellStyle(bodyStyle);
            Cell c11 = row.createCell(1);c11.setCellValue(st.getExtCode());c11.setCellStyle(bodyStyle);
            Cell c12 = row.createCell(2);c12.setCellValue(st.getProjectDescription());c12.setCellStyle(bodyStyle);
            double costValue = Double.parseDouble(st.getCost().isEmpty() ? "0" : st.getCost());  // convert String → double
            Cell c13 = row.createCell(3);
            c13.setCellValue(Helper.round(costValue));                          // write numeric value (ROUNDED TO 2 DECIMALS)
            c13.setCellStyle(totalEurStyle);
            Cell c14 = row.createCell(4);c14.setCellValue(st.getPractice());c14.setCellStyle(practiceStyle);
            Cell c15 = row.createCell(5);c15.setCellValue(st.getFte());c15.setCellStyle(fteStyle);
        }
        if (!items.isEmpty()) {
            sheet.setAutoFilter(new org.apache.poi.ss.util.CellRangeAddress(0, items.size(), 0, 5));
        }
        sheet.createFreezePane(0, 1);

        double grandTotalRaw = items.stream()
                .mapToDouble(item -> Double.parseDouble(item.getCost().isEmpty() ? "0" :item.getCost() ))
                .sum();
        double grandTotal = Helper.round(grandTotalRaw); // ROUNDED TO 2 DECIMALS

        int grandTotalRow = items.size()+1;
        Row footer = sheet.createRow(grandTotalRow);
        Cell c20 = footer.createCell(2);c20.setCellValue("Grand Total");c20.setCellStyle(headerStyle);
        Cell c21 = footer.createCell(3);c21.setCellValue(grandTotal);c21.setCellStyle(totalEurStyle);
        Cell c21b = footer.createCell(5);c21b.setCellValue(items.stream().mapToInt(ServiceTeam::getFte).sum());c21b.setCellStyle(fteStyle);

        int title2Row = grandTotalRow+3;
        Row title2 = sheet.createRow(title2Row);
        Cell c22 = title2.createCell(1);c22.setCellValue("Amount"); c22.setCellStyle(headerStyle);
        Cell c23 = title2.createCell(2);c23.setCellValue("OneErp details");c23.setCellStyle(headerStyle);

        int cogsRow = title2Row+1;
        Row cogs = sheet.createRow(cogsRow);
        Cell c24 = cogs.createCell(0);c24.setCellValue("COGS");c24.setCellStyle(bodyStyle);
        Cell c25 = cogs.createCell(1);c25.setCellValue(grandTotal);c25.setCellStyle(currencyStyle);
        Cell c26 = cogs.createCell(2);c26.setCellValue("Split on EXTs");c26.setCellStyle(bodyStyle);

        int gaRow = cogsRow+1;
        Row ga = sheet.createRow(gaRow);
        Cell c27 = ga.createCell(0);c27.setCellValue("G&A (10% COGS)");c27.setCellStyle(bodyStyle);
        Cell c28 = ga.createCell(1);c28.setCellValue(Helper.round(grandTotal*0.1));c28.setCellStyle(currencyStyle);
        Cell c29 = ga.createCell(2);c29.setCellValue("INT Code1");c29.setCellStyle(bodyStyle);

        int tpRow = gaRow+1;
        Row tp = sheet.createRow(tpRow);
        Cell c30 = tp.createCell(0);c30.setCellValue("TP (5% (COGS+G&A))");c30.setCellStyle(bodyStyle);
        Cell c31 = tp.createCell(1);c31.setCellValue(Helper.round(grandTotal*0.055));c31.setCellStyle(currencyStyle);
        Cell c32 = tp.createCell(2);c32.setCellValue("INT Code2");c32.setCellStyle(bodyStyle);

        int totalRow = tpRow+1;
        Row total = sheet.createRow(totalRow);
        Cell c33 = total.createCell(0);c33.setCellValue("Total Cost");c33.setCellStyle(bodyStyle);
        Cell c34 = total.createCell(1);c34.setCellValue(Helper.round(grandTotal*1.155));c34.setCellStyle(currencyStyle);

        for (int i = 0; i < 10; i++) {
            sheet.autoSizeColumn(i);
            if (i < 6) {
                // leave room for the filter arrow of the header
                sheet.setColumnWidth(i, Math.min(255 * 256, sheet.getColumnWidth(i) + 3 * 256));
            }
        }
    }


    private CellStyle getCurrencyStyle(Workbook workbook){
        CellStyle currencyStyle = workbook.createCellStyle();
        currencyStyle.setDataFormat(
                workbook.createDataFormat().getFormat("#,##0.00")
        );
        currencyStyle.setAlignment(HorizontalAlignment.RIGHT);
        currencyStyle.setVerticalAlignment(VerticalAlignment.CENTER);
        currencyStyle.setBorderBottom(BorderStyle.THIN);
        currencyStyle.setBorderTop(BorderStyle.THIN);
        currencyStyle.setBorderLeft(BorderStyle.THIN);
        currencyStyle.setBorderRight(BorderStyle.THIN);
        return currencyStyle;
    }

    private CellStyle getBoldCurrencyStyle(Workbook workbook){
        CellStyle style = getCurrencyStyle(workbook);
        Font font = workbook.createFont();
        font.setBold(true);
        style.setFont(font);
        return style;
    }

    private CellStyle getCenteredStyle(Workbook workbook, java.awt.Color fill){
        CellStyle style = getBodyStyle(workbook);
        style.setAlignment(HorizontalAlignment.CENTER);
        style.setVerticalAlignment(VerticalAlignment.CENTER);
        if (fill != null && style instanceof org.apache.poi.xssf.usermodel.XSSFCellStyle) {
            ((org.apache.poi.xssf.usermodel.XSSFCellStyle) style).setFillForegroundColor(
                    new org.apache.poi.xssf.usermodel.XSSFColor(fill, null));
            style.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        }
        return style;
    }

    private CellStyle getHeaderStyle(Workbook workbook){
        // === HEADER STYLE ===
        CellStyle headerStyle = workbook.createCellStyle();
        Font headerFont = workbook.createFont();
        headerFont.setBold(true);
        headerFont.setColor(IndexedColors.WHITE.getIndex());
        headerStyle.setFont(headerFont);
        headerStyle.setFillForegroundColor(IndexedColors.BLACK.getIndex());
        headerStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        headerStyle.setBorderTop(BorderStyle.THIN);
        headerStyle.setBorderBottom(BorderStyle.THIN);
        headerStyle.setBorderLeft(BorderStyle.THIN);
        headerStyle.setBorderRight(BorderStyle.THIN);
        headerStyle.setAlignment(HorizontalAlignment.CENTER);
        headerStyle.setVerticalAlignment(VerticalAlignment.CENTER);

        return headerStyle;
    }

    private CellStyle getBodyStyle(Workbook workbook){
        // === BODY STYLE ===
        CellStyle bodyStyle = workbook.createCellStyle();
        bodyStyle.setBorderTop(BorderStyle.THIN);
        bodyStyle.setBorderBottom(BorderStyle.THIN);
        bodyStyle.setBorderLeft(BorderStyle.THIN);
        bodyStyle.setBorderRight(BorderStyle.THIN);
        return bodyStyle;
    }
}
