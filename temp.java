
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.*;
import java.util.*;

public class ExcelUtils {

    public static void writeData(
            String filePath,
            String sheetName,
            HashMap<String, String> data) {

        File file = new File(filePath);

        // Create parent directories if required
        File parent = file.getParentFile();
        if (parent != null) {
            parent.mkdirs();
        }

        try (Workbook workbook = file.exists()
                ? WorkbookFactory.create(file)
                : new XSSFWorkbook()) {

            // Step 1: Check if sheet exists
            Sheet sheet = workbook.getSheet(sheetName);

            if (sheet == null) {
                sheet = workbook.createSheet(sheetName);
            }

            // Step 2: Get or create header row
            Row headerRow = sheet.getRow(0);

            if (headerRow == null) {
                headerRow = sheet.createRow(0);
            }

            // Step 3: Map existing column names to indexes
            Map<String, Integer> columnMap = new HashMap<>();

            for (Cell cell : headerRow) {
                String columnName = cell.getStringCellValue();
                columnMap.put(columnName, cell.getColumnIndex());
            }

            // Step 4: Add missing columns dynamically
            for (String columnName : data.keySet()) {

                if (!columnMap.containsKey(columnName)) {

                    int newColumnIndex = headerRow.getLastCellNum();

                    if (newColumnIndex < 0) {
                        newColumnIndex = 0;
                    }

                    Cell headerCell =
                            headerRow.createCell(newColumnIndex);

                    headerCell.setCellValue(columnName);

                    columnMap.put(columnName, newColumnIndex);
                }
            }

            // Step 5: Find next available row
            int newRowIndex = sheet.getLastRowNum() + 1;

            Row newRow = sheet.createRow(newRowIndex);

            // Step 6: Write data based on column names
            for (Map.Entry<String, String> entry
                    : data.entrySet()) {

                String columnName = entry.getKey();
                String value = entry.getValue();

                int columnIndex = columnMap.get(columnName);

                Cell cell = newRow.createCell(columnIndex);

                cell.setCellValue(value != null ? value : "");
            }

            // Step 7: Save workbook
            try (FileOutputStream fos =
                         new FileOutputStream(file)) {

                workbook.write(fos);
            }

            System.out.println("Data successfully written to Excel!");

        } catch (Exception e) {
            e.printStackTrace();
        }
    }
}

=================================================================================================================================================================================================================
 
package com.workbench.utils;   // change to match your project

import java.math.BigDecimal;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.time.format.DateTimeFormatterBuilder;
import java.time.format.DateTimeParseException;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.regex.Pattern;

/**
 * Compares one policy's data from Excel (originally fetched from the web page)
 * with the data read from the desktop application.
 *
 * Only the fields present in the Excel row are compared (key column excluded).
 * Field names in the app map must match the Excel column names (case-insensitive).
 *
 * Two values are treated as equal when they are:
 *   1) the same text (ignoring extra spaces, and optionally case), OR
 *   2) the same NUMBER   - ignores commas, currency symbols, a % sign and trailing decimals
 *                          e.g.  25  =  25.000000%     722,422,000  =  722422000.00
 *   3) the same DATE     - different formats are fine, e.g.  15-Jun-26  =  6/15/2026
 *
 * Status per field: MATCH | MISMATCH | MISSING_IN_APP
 */
public final class PolicyComparator {

    public static final String MATCH = "MATCH";
    public static final String MISMATCH = "MISMATCH";
    public static final String MISSING_IN_APP = "MISSING_IN_APP";

    /**
     * Slash dates such as 12/8/26 are ambiguous. false = month/day/year (12/8/26 = 8 Dec 2026),
     * true = day/month/year (12/8/26 = 12 Aug 2026). Dates with a month name (15-Jun-26) are never ambiguous.
     */
    private static final boolean DAY_FIRST = false;

    // number / money / percentage such as 1,250.00   $1250   25.000000%   (a plain "A1" is NOT a number)
    private static final Pattern NUMBER =
            Pattern.compile("^[$\u00A3\u20AC\u20B9]?\\s?-?\\d[\\d,]*(\\.\\d+)?\\s?%?$");

    private static final List<DateTimeFormatter> DATE_FORMATS = buildDateFormats();

    private PolicyComparator() {
    }

    /**
     * @param excelData  row read from Excel (column name -> value)
     * @param appData    details read from the desktop app (field name -> value); null/empty = policy not found
     * @param keyColumn  column holding the policy reference, e.g. "PolicyReference" (not compared)
     * @param ignoreCase true to ignore upper/lower case differences
     */
    public static Result compare(String policyRef, Map<String, String> excelData,
                                 Map<String, String> appData, String keyColumn, boolean ignoreCase) {
        Map<String, String> app = lowerCaseKeys(appData);
        boolean policyNotFound = app.isEmpty();

        List<FieldResult> fields = new ArrayList<>();
        for (Map.Entry<String, String> entry : excelData.entrySet()) {
            String field = entry.getKey();
            if (field.equalsIgnoreCase(keyColumn)) {
                continue;
            }
            String expected = entry.getValue() == null ? "" : entry.getValue();
            String actual = app.get(field.toLowerCase());

            String status;
            if (actual == null) {
                status = MISSING_IN_APP;
                actual = policyNotFound ? "(policy not found in app)" : "(field not found in app)";
            } else {
                status = valuesEqual(expected, actual, ignoreCase) ? MATCH : MISMATCH;
            }
            fields.add(new FieldResult(field, expected, actual, status));
        }
        return new Result(policyRef, fields);
    }

    // ------------------------------------------------------------ comparison
    static boolean valuesEqual(String expected, String actual, boolean ignoreCase) {
        String e = normalise(expected);
        String a = normalise(actual);

        // 1) plain text
        if (ignoreCase ? e.equalsIgnoreCase(a) : e.equals(a)) {
            return true;
        }
        // 2) numbers, money, percentages
        BigDecimal en = toNumber(e);
        BigDecimal an = toNumber(a);
        if (en != null && an != null) {
            return en.compareTo(an) == 0;              // 25 equals 25.000000
        }
        // 3) dates in different formats
        LocalDate ed = toDate(e);
        LocalDate ad = toDate(a);
        return ed != null && ad != null && ed.equals(ad);
    }

    private static String normalise(String value) {
        return value == null ? "" : value.replaceAll("\\s+", " ").trim();
    }

    private static BigDecimal toNumber(String value) {
        if (!NUMBER.matcher(value).matches()) {
            return null;
        }
        return new BigDecimal(value.replaceAll("[$\u00A3\u20AC\u20B9,%\\s]", ""));
    }

    private static LocalDate toDate(String value) {
        for (DateTimeFormatter format : DATE_FORMATS) {
            try {
                return LocalDate.parse(value, format);
            } catch (DateTimeParseException ignored) {
                // try the next format
            }
        }
        return null;
    }

    private static List<DateTimeFormatter> buildDateFormats() {
        List<String> patterns = new ArrayList<>(Arrays.asList(
                "d-MMM-yyyy", "d-MMM-yy", "d MMM yyyy", "d MMM yy", "d/MMM/yyyy", "yyyy-MM-dd"));
        if (DAY_FIRST) {
            patterns.addAll(Arrays.asList("d/M/yyyy", "d/M/yy", "d.M.yyyy"));
        } else {
            patterns.addAll(Arrays.asList("M/d/yyyy", "M/d/yy"));
        }
        List<DateTimeFormatter> formats = new ArrayList<>();
        for (String pattern : patterns) {
            formats.add(new DateTimeFormatterBuilder()
                    .parseCaseInsensitive()
                    .appendPattern(pattern)
                    .toFormatter(Locale.ENGLISH));
        }
        return formats;
    }

    private static Map<String, String> lowerCaseKeys(Map<String, String> source) {
        Map<String, String> result = new LinkedHashMap<>();
        if (source != null) {
            for (Map.Entry<String, String> e : source.entrySet()) {
                result.put(e.getKey().toLowerCase(), e.getValue());
            }
        }
        return result;
    }

    // ---------------------------------------------------------------- result
    public static final class FieldResult {
        public final String field;
        public final String excelValue;
        public final String appValue;
        public final String status;

        FieldResult(String field, String excelValue, String appValue, String status) {
            this.field = field;
            this.excelValue = excelValue;
            this.appValue = appValue;
            this.status = status;
        }
    }

    public static final class Result {
        private final String policyRef;
        private final List<FieldResult> fields;

        Result(String policyRef, List<FieldResult> fields) {
            this.policyRef = policyRef;
            this.fields = fields;
        }

        public String getPolicyRef() {
            return policyRef;
        }

        public List<FieldResult> getFields() {
            return fields;
        }

        public boolean isMatch() {
            for (FieldResult f : fields) {
                if (!MATCH.equals(f.status)) {
                    return false;
                }
            }
            return true;
        }

        public List<FieldResult> getFailures() {
            List<FieldResult> failures = new ArrayList<>();
            for (FieldResult f : fields) {
                if (!MATCH.equals(f.status)) {
                    failures.add(f);
                }
            }
            return failures;
        }

        public void print() {
            System.out.println("==================================================");
            System.out.println("Policy : " + policyRef + "   ->   " + (isMatch() ? "PASS" : "FAIL"));
            for (FieldResult f : fields) {
                System.out.println(String.format("  %-22s Excel: %-22s App: %-26s %s",
                        f.field, f.excelValue, f.appValue, f.status));
            }
        }

        /** Rows ready for ExcelUtil.writeRecords(...) to produce a comparison report sheet. */
        public List<Map<String, String>> toRecords() {
            List<Map<String, String>> records = new ArrayList<>();
            for (FieldResult f : fields) {
                Map<String, String> row = new LinkedHashMap<>();
                row.put("PolicyReference", policyRef);
                row.put("Field", f.field);
                row.put("ExcelValue", f.excelValue);
                row.put("AppValue", f.appValue);
                row.put("Status", f.status);
                records.add(row);
            }
            return records;
        }
    }
}


======================================================================================================================================================================================================================
    

// 1. Web page -> Excel (your web page object returns one Map per policy)
List<Map<String, String>> webData = webPage.fetchPolicies();
ExcelUtil.writeRecords(path, "WebData", webData);

// 2. Excel -> desktop app -> compare
List<Map<String, String>> rows = ExcelUtil.readRecords(path, "WebData");
List<Map<String, String>> report = new ArrayList<>();
SoftAssert soft = new SoftAssert();

for (Map<String, String> row : rows) {
    String ref = row.get("PolicyReference");

    searchPage.searchPolicy(ref);                         // your desktop page object
    Map<String, String> appData = policyPage.getPolicyDetails();   // field name -> value

    PolicyComparator.Result result =
            PolicyComparator.compare(ref, row, appData, "PolicyReference", true);
    result.print();
    report.addAll(result.toRecords());
    soft.assertTrue(result.isMatch(), "Policy " + ref + " differences: " + result.getFailures().size());
}

ExcelUtil.writeRecords(path, "Comparison", report);       // report sheet with coloured Status column
soft.assertAll();

==================================================================================================================================================================================================================
    // Policy Comparator
    package com.framework.utils;

import java.math.BigDecimal;
import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.regex.Pattern;

/**
 * Compares one policy's data from Excel (originally fetched from the web page)
 * with the data read from the desktop application.
 *
 * Only the fields present in the Excel row are compared (key column excluded).
 * Field names in the app map must match the Excel column names (case-insensitive).
 *
 * Status per field: MATCH | MISMATCH | MISSING_IN_APP
 */
public final class PolicyComparator {

    public static final String MATCH = "MATCH";
    public static final String MISMATCH = "MISMATCH";
    public static final String MISSING_IN_APP = "MISSING_IN_APP";

    // money / number such as 1,250.00  $1250  \u20B91,250 (a plain "A1" is NOT treated as a number)
    private static final Pattern NUMBER = Pattern.compile("^[$\u00A3\u20AC\u20B9]?\\s?-?\\d[\\d,]*(\\.\\d+)?$");

    private PolicyComparator() {
    }

    /**
     * @param excelData  row read from Excel (column name -> value)
     * @param appData    details read from the desktop app (field name -> value); null/empty = policy not found
     * @param keyColumn  column holding the policy reference, e.g. "PolicyReference" (not compared)
     * @param ignoreCase true to ignore upper/lower case differences
     */
    public static Result compare(String policyRef, Map<String, String> excelData,
                                 Map<String, String> appData, String keyColumn, boolean ignoreCase) {
        Map<String, String> app = lowerCaseKeys(appData);
        boolean policyNotFound = app.isEmpty();

        List<FieldResult> fields = new ArrayList<>();
        for (Map.Entry<String, String> entry : excelData.entrySet()) {
            String field = entry.getKey();
            if (field.equalsIgnoreCase(keyColumn)) {
                continue;
            }
            String expected = entry.getValue() == null ? "" : entry.getValue();
            String actual = app.get(field.toLowerCase());

            String status;
            if (actual == null) {
                status = MISSING_IN_APP;
                actual = policyNotFound ? "(policy not found in app)" : "(field not found in app)";
            } else {
                status = valuesEqual(expected, actual, ignoreCase) ? MATCH : MISMATCH;
            }
            fields.add(new FieldResult(field, expected, actual, status));
        }
        return new Result(policyRef, fields);
    }

    // ------------------------------------------------------------ comparison
    static boolean valuesEqual(String expected, String actual, boolean ignoreCase) {
        String e = normalise(expected);
        String a = normalise(actual);
        if (ignoreCase ? e.equalsIgnoreCase(a) : e.equals(a)) {
            return true;
        }
        BigDecimal en = toNumber(e);
        BigDecimal an = toNumber(a);
        return en != null && an != null && en.compareTo(an) == 0;   // 1,250.00 equals 1250
    }

    private static String normalise(String value) {
        return value == null ? "" : value.replaceAll("\\s+", " ").trim();
    }

    private static BigDecimal toNumber(String value) {
        if (!NUMBER.matcher(value).matches()) {
            return null;
        }
        return new BigDecimal(value.replaceAll("[$\u00A3\u20AC\u20B9,\\s]", ""));
    }

    private static Map<String, String> lowerCaseKeys(Map<String, String> source) {
        Map<String, String> result = new LinkedHashMap<>();
        if (source != null) {
            for (Map.Entry<String, String> e : source.entrySet()) {
                result.put(e.getKey().toLowerCase(), e.getValue());
            }
        }
        return result;
    }

    // ---------------------------------------------------------------- result
    public static final class FieldResult {
        public final String field;
        public final String excelValue;
        public final String appValue;
        public final String status;

        FieldResult(String field, String excelValue, String appValue, String status) {
            this.field = field;
            this.excelValue = excelValue;
            this.appValue = appValue;
            this.status = status;
        }
    }

    public static final class Result {
        private final String policyRef;
        private final List<FieldResult> fields;

        Result(String policyRef, List<FieldResult> fields) {
            this.policyRef = policyRef;
            this.fields = fields;
        }

        public String getPolicyRef() {
            return policyRef;
        }

        public List<FieldResult> getFields() {
            return fields;
        }

        public boolean isMatch() {
            for (FieldResult f : fields) {
                if (!MATCH.equals(f.status)) {
                    return false;
                }
            }
            return true;
        }

        public List<FieldResult> getFailures() {
            List<FieldResult> failures = new ArrayList<>();
            for (FieldResult f : fields) {
                if (!MATCH.equals(f.status)) {
                    failures.add(f);
                }
            }
            return failures;
        }

        public void print() {
            System.out.println("==================================================");
            System.out.println("Policy : " + policyRef + "   ->   " + (isMatch() ? "PASS" : "FAIL"));
            for (FieldResult f : fields) {
                System.out.println(String.format("  %-22s Excel: %-22s App: %-26s %s",
                        f.field, f.excelValue, f.appValue, f.status));
            }
        }

        /** Rows ready for ExcelUtil.writeRecords(...) to produce a comparison report sheet. */
        public List<Map<String, String>> toRecords() {
            List<Map<String, String>> records = new ArrayList<>();
            for (FieldResult f : fields) {
                Map<String, String> row = new LinkedHashMap<>();
                row.put("PolicyReference", policyRef);
                row.put("Field", f.field);
                row.put("ExcelValue", f.excelValue);
                row.put("AppValue", f.appValue);
                row.put("Status", f.status);
                records.add(row);
            }
            return records;
        }
    }
}


==================================================================================================================================================================================================================
// ExcelUtil ReadLastRow
public static Map<String, String> readLastRecord(String filePath, String sheetName) {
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
            return new LinkedHashMap<>();
        }

        List<String> headers = new ArrayList<>();
        for (int c = 0; c < headerRow.getLastCellNum(); c++) {
            headers.add(cellText(headerRow.getCell(c), formatter, evaluator));
        }

        // walk upwards from the bottom; the first row that has data is the last record
        for (int r = sheet.getLastRowNum(); r > firstRow; r--) {
            Map<String, String> record = rowToRecord(sheet.getRow(r), headers, formatter, evaluator);
            if (record != null) {
                return record;
            }
        }
    } catch (IOException e) {
        throw new IllegalStateException("Unable to read Excel file: " + filePath, e);
    }
    return new LinkedHashMap<>();   // header only / no data rows
}

/** Builds one record from a row, or returns null if the row is missing or completely blank. */
private static Map<String, String> rowToRecord(Row row, List<String> headers,
                                               DataFormatter formatter, FormulaEvaluator evaluator) {
    if (row == null) {
        return null;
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
    return hasData ? record : null;
}

-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
ExcelUtil.java
    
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

------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
DriverFactory.java
    package com.framework.driver;

package com.framework.driver;

import com.framework.config.ConfigReader;
import io.appium.java_client.windows.WindowsDriver;
import io.appium.java_client.windows.WindowsElement;
import io.github.bonigarcia.wdm.WebDriverManager;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebDriverException;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.chrome.ChromeOptions;
import org.openqa.selenium.remote.DesiredCapabilities;

import java.io.File;
import java.io.IOException;
import java.net.URL;
import java.util.LinkedHashSet;
import java.util.Set;

/**
 * Single place that creates, stores and quits drivers.
 * ThreadLocal keeps it safe for parallel execution later.
 */
public final class DriverFactory {

    private static final ThreadLocal<WebDriver> DRIVER = new ThreadLocal<>();
    private static final ThreadLocal<Process> APP_PROCESS = new ThreadLocal<>();

    private DriverFactory() {
    }

    public static WebDriver initDriver(DriverType type) {
        WebDriver driver;
        switch (type) {
            case WEB:
                driver = createChromeDriver();
                break;
            case DESKTOP:
                driver = createWindowsDriver();
                break;
            default:
                throw new IllegalArgumentException("Unsupported driver type: " + type);
        }
        DRIVER.set(driver);
        return driver;
    }

    /** Shared access point used by page objects and tests. */
    public static WebDriver getDriver() {
        WebDriver driver = DRIVER.get();
        if (driver == null) {
            throw new IllegalStateException("Driver not initialised. Call DriverFactory.initDriver() first.");
        }
        return driver;
    }

    public static void quitDriver() {
        WebDriver driver = DRIVER.get();
        if (driver != null) {
            try {
                driver.quit();
            } finally {
                DRIVER.remove();
            }
        }
        // desktop app that we launched ourselves
        Process process = APP_PROCESS.get();
        if (process != null) {
            process.destroy();
            APP_PROCESS.remove();
        }
    }

    // ---------------------------------------------------------------- web
    private static WebDriver createChromeDriver() {
        WebDriverManager.chromedriver().setup();

        ChromeOptions options = new ChromeOptions();
        options.addArguments("--remote-allow-origins=*");
        options.addArguments("--start-maximized");
        if (ConfigReader.getBoolean("web.headless")) {
            options.addArguments("--headless=new", "--window-size=1920,1080");
        }
        return new ChromeDriver(options);
    }

    // ------------------------------------------------------------ desktop
    /**
     * Launches the app ourselves and attaches to its window, instead of letting WinAppDriver
     * look for a window owned by the exact process it started. That lookup is what fails with
     * "Failed to locate opened application window with appId ... and processId ...".
     *
     * Steps: 1) Root (desktop) session  2) note windows already open  3) start the exe
     *        4) wait for the NEW window  5) open a session on that window (appTopLevelWindow)
     */
    private static WebDriver createWindowsDriver() {
        String exePath = ConfigReader.get("desktop.app");
        String titlePart = ConfigReader.get("desktop.window.title");
        int timeoutSec = Integer.parseInt(ConfigReader.get("desktop.launch.timeout"));

        WindowsDriver<WindowsElement> root = null;
        try {
            URL serverUrl = new URL(ConfigReader.get("desktop.server.url"));

            DesiredCapabilities rootCaps = windowsCaps();
            rootCaps.setCapability("app", "Root");
            root = new WindowsDriver<WindowsElement>(serverUrl, rootCaps);

            Set<String> alreadyOpen = findWindowHandles(root, titlePart);

            File exe = new File(exePath);
            Process process = new ProcessBuilder(exe.getAbsolutePath())
                    .directory(exe.getParentFile())
                    .start();
            APP_PROCESS.set(process);

            String handleHex = waitForNewWindowHandle(root, titlePart, alreadyOpen, timeoutSec);

            DesiredCapabilities appCaps = windowsCaps();
            appCaps.setCapability("appTopLevelWindow", handleHex);
            return new WindowsDriver<WindowsElement>(serverUrl, appCaps);

        } catch (IOException e) {
            throw new IllegalStateException("Could not launch desktop app: " + exePath, e);
        } finally {
            if (root != null) {
                try {
                    root.quit();
                } catch (Exception ignored) {
                    // desktop session no longer needed
                }
            }
        }
    }

    private static DesiredCapabilities windowsCaps() {
        DesiredCapabilities caps = new DesiredCapabilities();
        caps.setCapability("platformName", "Windows");
        caps.setCapability("deviceName", "WindowsPC");
        return caps;
    }

    /** Native handles (decimal strings) of all top-level windows whose title contains titlePart. */
    private static Set<String> findWindowHandles(WindowsDriver<WindowsElement> root, String titlePart) {
        Set<String> handles = new LinkedHashSet<>();
        try {
            for (WindowsElement window : root.findElementsByXPath("//Window[contains(@Name,'" + titlePart + "')]")) {
                String handle = window.getAttribute("NativeWindowHandle");
                if (handle != null && !handle.isEmpty()) {
                    handles.add(handle);
                }
            }
        } catch (WebDriverException ignored) {
            // window list can fail briefly while the app is starting; caller retries
        }
        return handles;
    }

    private static String waitForNewWindowHandle(WindowsDriver<WindowsElement> root, String titlePart,
                                                 Set<String> alreadyOpen, int timeoutSec) {
        long end = System.currentTimeMillis() + timeoutSec * 1000L;
        while (System.currentTimeMillis() < end) {
            for (String handle : findWindowHandles(root, titlePart)) {
                if (!alreadyOpen.contains(handle)) {
                    return Integer.toHexString(Integer.parseInt(handle));   // appTopLevelWindow needs hex
                }
            }
            try {
                Thread.sleep(2000);
            } catch (InterruptedException e) {
                Thread.currentThread().interrupt();
                break;
            }
        }
        throw new IllegalStateException("No new window containing '" + titlePart
                + "' appeared within " + timeoutSec + " seconds");
    }
}

===================================================================================================================================================================================================================
    // Excel Util 2
    package com.workbench.utils;   // change to match your project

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
 * Row 1 of the sheet is the header (column names), every row below it is one record.
 *
 *   writeDataInExcel : ONE map -> ONE new row appended at the bottom (new columns added if needed)
 *   clearSheet       : empties a sheet (call once at the start of a run to avoid old rows)
 *   writeRecords     : whole list -> sheet (replaces the sheet)
 *   readRecords      : sheet -> List<Map>
 *
 * All values are written as TEXT, so policy numbers keep leading zeros and never turn into 1.23E+10.
 */
public final class ExcelUtil {

    private ExcelUtil() {
    }

    // ------------------------------------------- WRITE ONE MAP AS ONE ROW (append)
    /**
     * Appends one row to the sheet.
     *   - key   = column name (header in row 1)
     *   - value = value written under that column
     * Creates the file and/or sheet if missing. If a key is not yet a column, a new column is
     * added at the end of the header. Pass a LinkedHashMap to keep the columns in your order.
     */
    public static void writeDataInExcel(String filePath, String sheetName, Map<String, String> data) {
        File file = new File(filePath);
        if (file.getParentFile() != null) {
            file.getParentFile().mkdirs();
        }

        try (Workbook workbook = openOrCreate(file)) {
            Sheet sheet = workbook.getSheet(sheetName);
            if (sheet == null) {
                sheet = workbook.createSheet(sheetName);
            }
            Row header = sheet.getRow(0);
            if (header == null) {
                header = sheet.createRow(0);
            }

            // existing column names -> column index
            DataFormatter formatter = new DataFormatter();
            Map<String, Integer> columnIndex = new LinkedHashMap<>();
            int lastCell = Math.max(header.getLastCellNum(), 0);
            for (int c = 0; c < lastCell; c++) {
                String name = formatter.formatCellValue(header.getCell(c)).trim();
                if (!name.isEmpty()) {
                    columnIndex.put(name, c);
                }
            }

            // add header cells for column names that are not in the sheet yet
            CellStyle headerStyle = null;
            int nextColumn = lastCell;
            for (String column : data.keySet()) {
                if (!columnIndex.containsKey(column)) {
                    if (headerStyle == null) {
                        headerStyle = createHeaderStyle(workbook);
                    }
                    Cell cell = header.createCell(nextColumn);
                    cell.setCellValue(column);
                    cell.setCellStyle(headerStyle);
                    columnIndex.put(column, nextColumn);
                    nextColumn++;
                }
            }

            // append the data as a new row at the bottom
            Row row = sheet.createRow(sheet.getLastRowNum() + 1);
            for (Map.Entry<String, String> entry : data.entrySet()) {
                int col = columnIndex.get(entry.getKey());
                String value = (entry.getValue() == null) ? "" : entry.getValue();
                row.createCell(col).setCellValue(value);

                int wanted = Math.min(Math.max(Math.max(value.length(), entry.getKey().length()) + 2, 10), 60) * 256;
                if (sheet.getColumnWidth(col) < wanted) {
                    sheet.setColumnWidth(col, wanted);
                }
            }

            try (OutputStream out = new FileOutputStream(file)) {
                workbook.write(out);
            }
        } catch (IOException e) {
            throw new IllegalStateException("Unable to write Excel file: " + filePath
                    + " (is it open in Excel?)", e);
        }
    }

    /** Removes all rows (header included) from one sheet. Other sheets are untouched. */
    public static void clearSheet(String filePath, String sheetName) {
        File file = new File(filePath);
        if (!file.exists() || file.length() == 0) {
            return;
        }
        try (Workbook workbook = openOrCreate(file)) {
            Sheet sheet = workbook.getSheet(sheetName);
            if (sheet == null) {
                return;
            }
            for (int r = sheet.getLastRowNum(); r >= 0; r--) {
                Row row = sheet.getRow(r);
                if (row != null) {
                    sheet.removeRow(row);
                }
            }
            try (OutputStream out = new FileOutputStream(file)) {
                workbook.write(out);
            }
        } catch (IOException e) {
            throw new IllegalStateException("Unable to clear sheet in: " + filePath
                    + " (is it open in Excel?)", e);
        }
    }

    // ------------------------------------------------- WRITE A WHOLE LIST (replace)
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

            CellStyle headerStyle = createHeaderStyle(workbook);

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

    private static CellStyle createHeaderStyle(Workbook workbook) {
        CellStyle style = workbook.createCellStyle();
        Font bold = workbook.createFont();
        bold.setBold(true);
        style.setFont(bold);
        style.setFillForegroundColor(IndexedColors.GREY_25_PERCENT.getIndex());
        style.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        return style;
    }

    private static String cellText(Cell cell, DataFormatter formatter, FormulaEvaluator evaluator) {
        if (cell == null) {
            return "";
        }
        String text = formatter.formatCellValue(cell, evaluator);
        return text == null ? "" : text.replaceAll("\\s+", " ").trim();
    }
}
