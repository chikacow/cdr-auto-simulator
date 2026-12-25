package vn.mercury.cdr;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.math.BigDecimal;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Locale;
import java.util.Set;

/** Reads the Customer ID / Subscription ID Excel file and creates its template. */
final class SubscriptionFile {
    /** IDs are placed in the cURL's URL, so only characters that are safe there are accepted. */
    private static final String ID = "[A-Za-z0-9._-]+";
    /** Excel keeps only 15 significant digits of a number. */
    private static final int EXCEL_NUMBER_DIGITS = 15;

    private SubscriptionFile() { }

    static Content read(Path source, String sheetName) throws IOException {
        try (InputStream input = Files.newInputStream(source); Workbook workbook = WorkbookFactory.create(input)) {
            Sheet sheet = workbook.getSheet(sheetName);
            if (sheet == null) throw new IOException("The worksheet '" + sheetName + "' was not found in the Excel file.");
            Row header = sheet.getRow(sheet.getFirstRowNum());
            int customerColumn = findColumn(header, Set.of("customerid"));
            int subscriptionColumn = findColumn(header, Set.of("subscriptionid", "subscriberid"));
            if (customerColumn < 0 || subscriptionColumn < 0) {
                throw new IOException("The first row must contain the Customer ID and Subscription ID columns. Use Create subscription template to get a valid file.");
            }

            Set<Subscription> unique = new LinkedHashSet<>();
            List<String> problems = new ArrayList<>();
            int filledRows = 0;
            for (int index = header.getRowNum() + 1; index <= sheet.getLastRowNum(); index++) {
                Row row = sheet.getRow(index);
                if (row == null) continue;
                String customerId = text(row.getCell(customerColumn));
                String subscriptionId = text(row.getCell(subscriptionColumn));
                if (customerId.isEmpty() && subscriptionId.isEmpty()) continue;
                filledRows++;
                String problem = problem("Customer ID", customerId, row.getCell(customerColumn));
                if (problem == null) problem = problem("Subscription ID", subscriptionId, row.getCell(subscriptionColumn));
                if (problem == null) unique.add(new Subscription(customerId, subscriptionId));
                else problems.add("Row " + (index + 1) + ": " + problem);
            }
            if (!problems.isEmpty()) {
                int shown = Math.min(problems.size(), 10);
                throw new IOException("Fix these rows and try again:\n" + String.join("\n", problems.subList(0, shown))
                        + (problems.size() > shown ? "\n... and " + (problems.size() - shown) + " more" : ""));
            }
            if (unique.isEmpty()) throw new IOException("The worksheet has no subscriptions below the header row.");
            return new Content(List.copyOf(unique), filledRows - unique.size());
        }
    }

    static void writeTemplate(Path target) throws IOException {
        try (Workbook workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet("Subscriptions");
            CellStyle headerStyle = workbook.createCellStyle();
            Font font = workbook.createFont();
            font.setBold(true);
            headerStyle.setFont(font);
            // Text columns keep leading zeros and long IDs exactly as typed.
            CellStyle textStyle = workbook.createCellStyle();
            textStyle.setDataFormat(workbook.createDataFormat().getFormat("@"));
            Row header = sheet.createRow(0);
            String[] titles = {"Customer ID", "Subscription ID"};
            for (int column = 0; column < titles.length; column++) {
                Cell cell = header.createCell(column);
                cell.setCellValue(titles[column]);
                cell.setCellStyle(headerStyle);
                sheet.setColumnWidth(column, 32 * 256);
                sheet.setDefaultColumnStyle(column, textStyle);
            }
            sheet.createFreezePane(0, 1);
            try (OutputStream output = Files.newOutputStream(target)) { workbook.write(output); }
        }
    }

    private static int findColumn(Row header, Set<String> names) {
        if (header == null) return -1;
        for (Cell cell : header) {
            if (names.contains(text(cell).toLowerCase(Locale.ROOT).replaceAll("[\\s_]+", ""))) return cell.getColumnIndex();
        }
        return -1;
    }

    private static String problem(String name, String value, Cell cell) {
        if (value.isEmpty()) return name + " is missing.";
        if (!value.matches(ID)) return name + " '" + value + "' may contain only letters, digits, dot, dash and underscore.";
        if (type(cell) == CellType.NUMERIC && value.length() > EXCEL_NUMBER_DIGITS) {
            return name + " is too long for an Excel number and may have lost digits. Format the cell as Text and enter it again.";
        }
        return null;
    }

    /** Reads numbers in full, because Excel's display format can shorten a long ID to 1.23E+11. */
    private static String text(Cell cell) {
        if (cell == null) return "";
        return switch (type(cell)) {
            case NUMERIC -> BigDecimal.valueOf(cell.getNumericCellValue()).stripTrailingZeros().toPlainString();
            case STRING -> cell.getStringCellValue().strip();
            case BLANK -> "";
            default -> new DataFormatter().formatCellValue(cell).strip();
        };
    }

    private static CellType type(Cell cell) {
        return cell.getCellType() == CellType.FORMULA ? cell.getCachedFormulaResultType() : cell.getCellType();
    }

    record Subscription(String customerId, String subscriptionId) { }

    record Content(List<Subscription> subscriptions, int duplicates) { }
}
