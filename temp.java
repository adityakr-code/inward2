package com.framework.utils;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.FormulaEvaluator;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Map;
import java.util.Set;

/**
 * Generic Excel helper. One row = one record = Map<columnName, value>.
 * Row 1 of the sheet is the header.
 *
 *   writeRecords : List<Map> -> sheet (creates the file if missing, replaces only that sheet)
 *   readRecords  : sheet     -> List<Map>
 *
 * All values are written as TEXT, so policy numbers keep leading zeros and never turn into 1.23E+10.
 */
public final class ExcelUtil {

    private ExcelUtil() {
    }

    // ------------------------------------------------------------------ WRITE
    public static void writeRecords(String filePath, String sheetName, List<Map<String, String>> records) {
        File file = new File(filePath);
        if (file.getParentFile() != null) {
            file.getParentFile().mkdirs();
        }

        try (Workbook workbook = openOrCreate(file)) {
            Sheet existing = workbook.getSheet(sheetName);
            if (existing != null) {
                workbook.removeSheetAt(workbook.getSheetIndex(existing));   // replace only this sheet
            }
            Sheet sheet = workbook.createSheet(sheetName);

            // header = all column names, in first-seen order
            Set<String> headerSet = new LinkedHashSet<>();
            for (Map<String, String> record : records) {
                headerSet.addAll(record.keySet());
            }
            List<String> headers = new ArrayList<>(headerSet);

            CellStyle headerStyle = workbook.createCellStyle();
            Font bold = workbook.createFont();
            bold.setBold(true);
            headerStyle.setFont(bold);
            headerStyle.setFillForegroundColor(IndexedColors.GREY_25_PERCENT.getIndex());
            headerStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);

            CellStyle okStyle = workbook.createCellStyle();
            okStyle.setFillForegroundColor(IndexedColors.LIGHT_GREEN.getIndex());
            okStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);

            CellStyle badStyle = workbook.createCellStyle();
            badStyle.setFillForegroundColor(IndexedColors.ROSE.getIndex());
            badStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);

            int statusCol = headers.indexOf("Status");   // optional: colour a column named "Status"
            int[] maxLen = new int[headers.size()];

            Row headerRow = sheet.createRow(0);
            for (int c = 0; c < headers.size(); c++) {
                Cell cell = headerRow.createCell(c);
                cell.setCellValue(headers.get(c));
                cell.setCellStyle(headerStyle);
                maxLen[c] = headers.get(c).length();
            }

            for (int r = 0; r < records.size(); r++) {
                Row row = sheet.createRow(r + 1);
                for (int c = 0; c < headers.size(); c++) {
                    String value = records.get(r).get(headers.get(c));
                    value = (value == null) ? "" : value;
                    Cell cell = row.createCell(c);
                    cell.setCellValue(value);
                    maxLen[c] = Math.max(maxLen[c], value.length());
                    if (c == statusCol) {
                        cell.setCellStyle("MATCH".equals(value) ? okStyle : badStyle);
                    }
                }
            }

            for (int c = 0; c < headers.size(); c++) {
                sheet.setColumnWidth(c, Math.min(Math.max(maxLen[c] + 2, 10), 60) * 256);
            }

            try (OutputStream out = new FileOutputStream(file)) {
                workbook.write(out);
            }
        } catch (IOException e) {
            throw new IllegalStateException("Unable to write Excel file: " + filePath
                    + " (is it open in Excel?)", e);
        }
    }

    // ------------------------------------------------------------------- READ
    public static List<Map<String, String>> readRecords(String filePath, String sheetName) {
        List<Map<String, String>> records = new ArrayList<>();
        DataFormatter formatter = new DataFormatter();

        try (InputStream in = new FileInputStream(filePath);
             Workbook workbook = WorkbookFactory.create(in)) {

            FormulaEvaluator evaluator = workbook.getCreationHelper().createFormulaEvaluator();
            Sheet sheet = (sheetName == null || sheetName.isEmpty())
                    ? workbook.getSheetAt(0)
                    : workbook.getSheet(sheetName);
            if (sheet == null) {
                throw new IllegalArgumentException("Sheet '" + sheetName + "' not found in " + filePath);
            }

            int firstRow = sheet.getFirstRowNum();
            Row headerRow = sheet.getRow(firstRow);
            if (headerRow == null) {
                return records;
            }

            List<String> headers = new ArrayList<>();
            for (int c = 0; c < headerRow.getLastCellNum(); c++) {
                headers.add(cellText(headerRow.getCell(c), formatter, evaluator));
            }

            for (int r = firstRow + 1; r <= sheet.getLastRowNum(); r++) {
                Row row = sheet.getRow(r);
                if (row == null) {
                    continue;
                }
                Map<String, String> record = new LinkedHashMap<>();
                boolean hasData = false;
                for (int c = 0; c < headers.size(); c++) {
                    String header = headers.get(c);
                    if (header.isEmpty()) {
                        continue;
                    }
                    String value = cellText(row.getCell(c), formatter, evaluator);
                    if (!value.isEmpty()) {
                        hasData = true;
                    }
                    record.put(header, value);
                }
                if (hasData) {                       // skip completely blank rows
                    records.add(record);
                }
            }
        } catch (IOException e) {
            throw new IllegalStateException("Unable to read Excel file: " + filePath, e);
        }
        return records;
    }

    // ---------------------------------------------------------------- HELPERS
    private static Workbook openOrCreate(File file) throws IOException {
        if (file.exists() && file.length() > 0) {
            try (InputStream in = new FileInputStream(file)) {
                return WorkbookFactory.create(in);    // loaded into memory, safe to write back to same file
            }
        }
        return new XSSFWorkbook();
    }

    private static String cellText(Cell cell, DataFormatter formatter, FormulaEvaluator evaluator) {
        if (cell == null) {
            return "";
        }
        String text = formatter.formatCellValue(cell, evaluator);
        return text == null ? "" : text.replaceAll("\\s+", " ").trim();
    }
}
