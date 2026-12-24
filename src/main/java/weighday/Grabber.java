package weighday;

import helpers.DateHelper;
import helpers.SpreadsheetRowHelper;
import helpers.WorkflowSupport;
import launchers.DesktopWorkspace;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.WebDriverWait;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.time.Duration;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.time.format.DateTimeParseException;
import java.util.ArrayList;
import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Set;

/**
 * Temporary script to check each cat on DCWorkbook.xlsx -> Prescriptions against
 * iShelters Medications history and delete rows that are already recorded for that day.
 */
public final class Grabber {
    private static final String PRODUCTION_BASE_URL = "https://ishelter.ishelters.com";
    private static final DateTimeFormatter HISTORY_DATE_FORMAT =
            DateTimeFormatter.ofPattern("M/d/yyyy");

    private Grabber() {
    }

    public static void main(String[] args) throws IOException {
        String username = requireEnvironmentVariable("USER_PROD");
        String password = requireEnvironmentVariable("PASS_PROD");

        Path dcWorkbookPath = args.length > 0
                ? Path.of(args[0])
                : DesktopWorkspace.ensureWorkbooksInitialized().resolve(DesktopWorkspace.DC_WORKBOOK);
        if (!Files.exists(dcWorkbookPath)) {
            throw new IllegalStateException("DCWorkbook.xlsx not found at " + dcWorkbookPath);
        }
        SpreadsheetRowHelper.ensureWorkbookClosed(dcWorkbookPath.toFile());

        Workbook loaded;
        try (FileInputStream in = new FileInputStream(dcWorkbookPath.toFile())) {
            loaded = new XSSFWorkbook(in);
        }

        try (Workbook workbook = loaded) {
            Sheet prescriptionsSheet = workbook.getSheet("Prescriptions");
            if (prescriptionsSheet == null) {
                throw new IllegalStateException(
                        "DCWorkbook.xlsx is missing the 'Prescriptions' sheet.");
            }

            List<PrescriptionRow> sheetRows = readPrescriptionRows(prescriptionsSheet);
            if (sheetRows.isEmpty()) {
                System.out.println("No rows found on DCWorkbook.xlsx -> Prescriptions.");
                return;
            }

            Map<String, Set<MedicationEntry>> iSheltersMedicationsByCat = new LinkedHashMap<>();
            for (PrescriptionRow row : sheetRows) {
                iSheltersMedicationsByCat.putIfAbsent(row.catName, new HashSet<>());
            }

            WebDriver driver = new ChromeDriver();
            try {
                WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(15));
                driver.get(PRODUCTION_BASE_URL + "/");
                wait.until(ExpectedConditions.presenceOfElementLocated(By.id("email")));
                driver.findElement(By.id("email")).sendKeys(username);
                driver.findElement(By.id("password")).sendKeys(password);
                driver.findElement(By.id("submit")).click();

                wait.until(ExpectedConditions.elementToBeClickable(
                        By.cssSelector("a[href='/as/']"))).click();

                for (Map.Entry<String, Set<MedicationEntry>> entry : iSheltersMedicationsByCat.entrySet()) {
                    String catName = entry.getKey();
                    driver.get(PRODUCTION_BASE_URL + "/as/");
                    WorkflowSupport.openAnimalFromSearch(driver, catName, "Grabber: " + catName);
                    readExistingMedications(driver, entry.getValue());
                }
            } finally {
                driver.quit();
            }

            List<Integer> rowsToDelete = new ArrayList<>();
            for (PrescriptionRow row : sheetRows) {
                Set<MedicationEntry> existing = iSheltersMedicationsByCat.get(row.catName);
                MedicationEntry candidate = new MedicationEntry(
                        row.dateGiven, row.medication.toLowerCase());
                if (existing != null && existing.contains(candidate)) {
                    rowsToDelete.add(row.rowIndex);
                    System.out.println("Removing duplicate row " + (row.rowIndex + 1) + ": "
                            + row.catName + " | " + row.dateGiven + " | " + row.medication);
                }
            }

            if (rowsToDelete.isEmpty()) {
                System.out.println("No duplicate prescriptions found on iShelters.");
                return;
            }

            for (int i = rowsToDelete.size() - 1; i >= 0; i--) {
                deleteRowAndShiftUp(prescriptionsSheet, rowsToDelete.get(i));
            }

            try (FileOutputStream out = new FileOutputStream(dcWorkbookPath.toFile())) {
                workbook.write(out);
            }
            System.out.println("Removed " + rowsToDelete.size() + " duplicate row(s) from "
                    + dcWorkbookPath.toAbsolutePath());
        }
    }

    private static List<PrescriptionRow> readPrescriptionRows(Sheet sheet) {
        List<PrescriptionRow> rows = new ArrayList<>();
        DataFormatter formatter = new DataFormatter();
        int lastRow = sheet.getLastRowNum();
        for (int rowIndex = 1; rowIndex <= lastRow; rowIndex++) {
            Row row = sheet.getRow(rowIndex);
            if (row == null || isRowBlank(row)) {
                continue;
            }
            String catName = formatter.formatCellValue(row.getCell(0)).trim();
            String medication = formatter.formatCellValue(row.getCell(1)).trim();
            LocalDate dateGiven = readDate(row.getCell(6), formatter);
            if (!catName.isEmpty() && !medication.isEmpty() && dateGiven != null) {
                rows.add(new PrescriptionRow(rowIndex, catName, medication, dateGiven));
            }
        }
        return rows;
    }

    private static void readExistingMedications(
            WebDriver driver, Set<MedicationEntry> out) {
        WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(15));
        wait.until(ExpectedConditions.elementToBeClickable(
                By.cssSelector("a[href^='medHist.php?id=']"))).click();
        wait.until(ExpectedConditions.urlContains("medHist.php?id="));
        wait.until(ExpectedConditions.presenceOfElementLocated(By.cssSelector("body")));

        WebElement medications = findMedicationsTable(driver);
        if (medications == null) {
            return;
        }
        for (WebElement row : medications.findElements(By.cssSelector("tbody tr"))) {
            List<WebElement> cells = row.findElements(By.cssSelector("td"));
            if (cells.size() < 3) {
                continue;
            }
            String givenText = cells.get(1).getText().trim();
            String medication = cells.get(2).getText().trim();
            if (givenText.isEmpty() || medication.isEmpty()) {
                continue;
            }
            LocalDate givenDate = parseHistoryDate(givenText);
            if (givenDate != null) {
                out.add(new MedicationEntry(givenDate, medication.toLowerCase()));
            }
        }
    }

    private static WebElement findMedicationsTable(WebDriver driver) {
        List<WebElement> tables = driver.findElements(By.xpath(
                "//*[self::h1 or self::h2 or self::h3 or self::h4 or self::h5]"
                        + "[normalize-space()='Medications']/following::table[1]"));
        if (tables.isEmpty()) {
            return null;
        }
        List<WebElement> headings = tables.get(0).findElements(By.cssSelector("thead th"));
        if (headings.isEmpty()) {
            headings = tables.get(0).findElements(By.cssSelector("tr:first-child th, tr:first-child td"));
        }
        String headerText = headings.stream()
                .map(WebElement::getText)
                .reduce("", (left, right) -> left + " " + right)
                .toLowerCase();
        return headerText.contains("given") && headerText.contains("medication")
                ? tables.get(0)
                : null;
    }

    private static void deleteRowAndShiftUp(Sheet sheet, int rowIndex) {
        int lastRow = sheet.getLastRowNum();
        if (rowIndex < 0 || rowIndex > lastRow) {
            return;
        }
        if (rowIndex == lastRow) {
            Row row = sheet.getRow(rowIndex);
            if (row != null) {
                sheet.removeRow(row);
            }
        } else {
            sheet.shiftRows(rowIndex + 1, lastRow, -1, true, false);
        }
    }

    private static boolean isRowBlank(Row row) {
        for (Cell cell : row) {
            if (cell != null && cell.getCellType() != CellType.BLANK
                    && !cell.toString().trim().isEmpty()) {
                return false;
            }
        }
        return true;
    }

    private static LocalDate readDate(Cell cell, DataFormatter formatter) {
        if (cell == null) {
            return null;
        }
        try {
            LocalDate date = DateHelper.getCellValueAsDate(cell);
            if (date != null) {
                return date;
            }
        } catch (RuntimeException ignored) {
        }
        return parseHistoryDate(formatter.formatCellValue(cell));
    }

    private static LocalDate parseHistoryDate(String text) {
        if (text == null || text.isBlank()) {
            return null;
        }
        try {
            return LocalDate.parse(text.trim(), HISTORY_DATE_FORMAT);
        } catch (DateTimeParseException ignored) {
            return null;
        }
    }

    private static String requireEnvironmentVariable(String name) {
        String value = System.getenv(name);
        if (value == null || value.isBlank()) {
            throw new IllegalStateException("Missing required environment variable: " + name);
        }
        return value;
    }

    private record PrescriptionRow(
            int rowIndex, String catName, String medication, LocalDate dateGiven) {
    }

    private record MedicationEntry(LocalDate givenDate, String medicationLower) {
    }
}
