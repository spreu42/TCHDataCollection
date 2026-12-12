package weighday;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.Select;
import org.openqa.selenium.support.ui.WebDriverWait;

import helpers.WorkflowSupport;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.math.BigDecimal;
import java.math.RoundingMode;
import java.nio.file.Files;
import java.nio.file.Path;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.time.format.DateTimeParseException;
import java.util.ArrayList;
import java.util.Comparator;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.time.Duration;

public final class WeighDayWorkflow {
    public static final BigDecimal WEIGHT_LOSS_ALERT_PERCENT = new BigDecimal("0.05");
    public static final BigDecimal WEIGHT_GAIN_ALERT_OUNCES = new BigDecimal("7");
    public static final int MINIMUM_SHELTER_DAYS = 14;
    public static final String ROSTER_SHEET = "Weigh Day";
    public static final String REPORT_SHEET = "Problem Weights";

    private static final String DEFAULT_BLUE_WORKBOOK =
            "src/main/java/weighday/BlueQGreenWD.xlsx";
    private static final String DEFAULT_PURPLE_WORKBOOK =
            "src/main/java/weighday/PurpleWD.xlsx";
    private static final String PRODUCTION_BASE_URL =
            "https://ishelter.ishelters.com";
    private static final int FIRST_DATA_ROW = 4;
    private static final LocalDate[] WEIGHT_DATES = {
            LocalDate.of(2026, 9, 26),
            LocalDate.of(2026, 10, 31),
            LocalDate.of(2026, 11, 28)
    };
    private static final DateTimeFormatter WEIGHT_HEADER_DATE_FORMAT =
            DateTimeFormatter.ofPattern("M/d/yy");

    private WeighDayWorkflow() {
    }

    public static boolean isEligible(LocalDate joinedDate, LocalDate weighDay) {
        if (weighDay == null) {
            throw new IllegalArgumentException("A weigh-day date is required.");
        }
        return joinedDate != null
                && !joinedDate.isAfter(weighDay.minusDays(MINIMUM_SHELTER_DAYS));
    }

    public static boolean isFleaTreatmentDue(LocalDate lastTreatmentDate, LocalDate weighDay) {
        if (weighDay == null) {
            throw new IllegalArgumentException("A weigh-day date is required.");
        }
        return lastTreatmentDate != null
                && !lastTreatmentDate.plusMonths(1).isAfter(weighDay);
    }

    public static boolean isProblemWeight(BigDecimal previousPounds, BigDecimal currentPounds) {
        if (previousPounds == null || currentPounds == null
                || previousPounds.signum() <= 0 || currentPounds.signum() <= 0) {
            return false;
        }
        BigDecimal changeFraction = currentPounds.subtract(previousPounds)
                .abs()
                .divide(previousPounds, 8, RoundingMode.HALF_UP);
        return changeFraction.compareTo(WEIGHT_LOSS_ALERT_PERCENT) >= 0;
    }

    public static void syncShelterRoster(Path blueWorkbook, Path purpleWorkbook) throws IOException {
        if (blueWorkbook == null || purpleWorkbook == null) {
            throw new IllegalArgumentException("Both roster workbook paths are required.");
        }

        String username = requireEnvironmentVariable("USER_PROD");
        String password = requireEnvironmentVariable("PASS_PROD");
        List<CatRecord> blueCats = new ArrayList<>();
        List<CatRecord> purpleCats = new ArrayList<>();

        WebDriver driver = new ChromeDriver();
        try {
            WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(15));
            driver.get(PRODUCTION_BASE_URL + "/");
            wait.until(ExpectedConditions.presenceOfElementLocated(By.id("email")));
            driver.findElement(By.id("email")).sendKeys(username);
            driver.findElement(By.id("password")).sendKeys(password);
            driver.findElement(By.id("submit")).click();

            wait.until(ExpectedConditions.elementToBeClickable(By.cssSelector("a[href='/as/']"))).click();
            wait.until(ExpectedConditions.elementToBeClickable(
                    By.cssSelector("a[href='locate.php']"))).click();
            wait.until(ExpectedConditions.presenceOfElementLocated(
                    By.cssSelector("table.sortable tbody tr")));

            List<WebElement> rows = driver.findElements(
                    By.cssSelector("table.sortable tbody tr"));
            for (WebElement row : rows) {
                String location = readTableCell(row, "Location");
                if (!"\"O\" Street Shelter".equals(location)) {
                    continue;
                }

                String subLocation = readTableCell(row, "Sub-Location");
                boolean purple = !subLocation.isEmpty()
                        && Character.toUpperCase(subLocation.charAt(0)) == 'P';

                String species = readTableCell(row, "Species");
                if (!species.isEmpty() && !"Cat".equalsIgnoreCase(species)) {
                    continue;
                }

                WebElement nameLink = findTableCell(row, "Name")
                        .findElement(By.cssSelector("a.animal"));
                String name = nameLink.getText().trim();
                String code = readTableCell(row, "Code");
                String chip = chipLastFour(readTableCell(row, "Microchip"));

                CatRecord cat = new CatRecord(
                        subLocation, name, code, chip, null,
                        new ArrayList<>(), new ArrayList<>());
                if (purple) {
                    purpleCats.add(cat);
                } else {
                    blueCats.add(cat);
                }
            }

            populateCheckInDates(driver, blueCats, "BlueQGreenWD");
            populateCheckInDates(driver, purpleCats, "PurpleWD");
        } finally {
            driver.quit();
        }

        updateRosterWorkbook(blueCats, blueWorkbook);
        updateRosterWorkbook(purpleCats, purpleWorkbook);
        System.out.println("Updated Blue/Q/Green roster: " + blueWorkbook.toAbsolutePath()
                + " (" + blueCats.size() + " cats)");
        System.out.println("Updated Purple roster: " + purpleWorkbook.toAbsolutePath()
                + " (" + purpleCats.size() + " cats)");
    }

    private static void populateCheckInDates(
            WebDriver driver, List<CatRecord> cats, String workbookName) {
        for (int index = 0; index < cats.size(); index++) {
            CatRecord cat = cats.get(index);
            driver.get(PRODUCTION_BASE_URL + "/as/");
            String sourceCell = workbookName + " row " + (FIRST_DATA_ROW + index + 1);
            WorkflowSupport.openAnimalFromSearch(driver, cat.name, sourceCell);
            cat.checkInDate = readLatestCheckInDate(driver, cat.name);
            cat.weightsByDate.putAll(readMedicalHistoryWeights(driver, cat.name));
        }
    }

    private static LocalDate readLatestCheckInDate(WebDriver driver, String catName) {
        WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(15));
        Select history = new Select(wait.until(
                ExpectedConditions.elementToBeClickable(By.cssSelector("select.history"))));
        history.selectByVisibleText("Check-In History");
        wait.until(ExpectedConditions.urlContains("check.php?id="));
        wait.until(ExpectedConditions.presenceOfElementLocated(By.cssSelector("table.sortable")));

        LocalDate latestDate = null;
        DateTimeFormatter dateFormat = DateTimeFormatter.ofPattern("M/d/uuuu");
        List<WebElement> dateCells = driver.findElements(
                By.cssSelector("table.sortable tbody td[data-label='Check-In Date']"));
        for (WebElement dateCell : dateCells) {
            String dateText = dateCell.getText().trim();
            if (dateText.isEmpty()) {
                continue;
            }
            LocalDate date;
            try {
                date = LocalDate.parse(dateText, dateFormat);
            } catch (DateTimeParseException e) {
                throw new IllegalStateException(
                        "Could not parse Check-In Date '" + dateText + "' for cat '" + catName + "'.",
                        e);
            }
            if (latestDate == null || date.isAfter(latestDate)) {
                latestDate = date;
            }
        }

        wait.until(ExpectedConditions.elementToBeClickable(
                By.cssSelector("a[href^='/ap/profile.php?id=']"))).click();
        wait.until(ExpectedConditions.presenceOfElementLocated(By.cssSelector("select.history")));
        wait.until(ExpectedConditions.elementToBeClickable(
                By.cssSelector("a[href^='medHist.php?id=']"))).click();
        wait.until(ExpectedConditions.urlContains("medHist.php?id="));
        return latestDate;
    }

    private static Map<LocalDate, BigDecimal> readMedicalHistoryWeights(
            WebDriver driver, String catName) {
        By checkUpsTable = By.xpath(
                "//h2[normalize-space()='Check-Ups']/following-sibling::table[1]");
        WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(15));
        wait.until(ExpectedConditions.presenceOfElementLocated(checkUpsTable));

        Map<LocalDate, BigDecimal> weightsByDate = new LinkedHashMap<>();
        for (LocalDate date : WEIGHT_DATES) {
            weightsByDate.put(date, null);
        }

        List<WebElement> rows = driver.findElements(By.xpath(
                "//h2[normalize-space()='Check-Ups']/following-sibling::table[1]/tbody/tr"));
        DateTimeFormatter historyDateFormat = DateTimeFormatter.ofPattern("M/d/uuuu");
        for (WebElement row : rows) {
            List<WebElement> cells = row.findElements(By.tagName("td"));
            if (cells.size() < 4) {
                continue;
            }

            String dateText = cells.get(1).getText().trim();
            if (dateText.isEmpty()) {
                continue;
            }
            LocalDate date;
            try {
                date = LocalDate.parse(dateText, historyDateFormat);
            } catch (DateTimeParseException e) {
                throw new IllegalStateException(
                        "Could not parse Medical History date '" + dateText
                                + "' for cat '" + catName + "'.",
                        e);
            }
            if (!weightsByDate.containsKey(date) || weightsByDate.get(date) != null) {
                continue;
            }

            String weightText = cells.get(3).getText().trim();
            if (weightText.isEmpty() || "NA".equalsIgnoreCase(weightText)) {
                continue;
            }
            String poundsText = weightText.replaceAll("(?i)\\s*lb\\.?\\s*$", "").trim();
            try {
                weightsByDate.put(date, new BigDecimal(poundsText));
            } catch (NumberFormatException e) {
                throw new IllegalStateException(
                        "Could not parse weight '" + weightText + "' for cat '" + catName
                                + "' on " + dateText + ".",
                        e);
            }
        }
        return weightsByDate;
    }

    private static String requireEnvironmentVariable(String name) {
        String value = System.getenv(name);
        if (value == null || value.trim().isEmpty()) {
            throw new IllegalStateException("Required environment variable is not set: " + name);
        }
        return value;
    }

    private static WebElement findTableCell(WebElement row, String dataLabel) {
        return row.findElement(By.cssSelector("td[data-label='" + dataLabel + "']"));
    }

    private static String readTableCell(WebElement row, String dataLabel) {
        return findTableCell(row, dataLabel).getText().trim();
    }

    private static String chipLastFour(String microchip) {
        String digits = microchip == null
                ? ""
                : microchip.replaceAll("[^0-9]", "").trim();
        if (digits.isEmpty()) {
            return "";
        }
        String lastFour = digits.length() <= 4
                ? digits
                : digits.substring(digits.length() - 4);
        return "'" + lastFour;
    }

    private static void updateRosterWorkbook(List<CatRecord> cats, Path workbookPath)
            throws IOException {
        Workbook loadedWorkbook;
        try (FileInputStream input = new FileInputStream(workbookPath.toFile())) {
            loadedWorkbook = new XSSFWorkbook(input);
        }
        try (Workbook workbook = loadedWorkbook) {
            Sheet roster = workbook.getSheet(ROSTER_SHEET);
            if (roster == null) {
                throw new IllegalStateException(
                        "Workbook is missing the '" + ROSTER_SHEET + "' sheet: " + workbookPath);
            }

            Row header = roster.getRow(FIRST_DATA_ROW - 1);
            if (header == null) {
                throw new IllegalStateException(
                        "Workbook is missing its roster header row: " + workbookPath);
            }
            int locationColumn = findHeaderColumn(header, "Location");
            int nameColumn = findHeaderColumn(header, "Cat Name");
            int codeColumn = findHeaderColumn(header, "Code");
            int chipColumn = findHeaderColumn(header, "Chip #");
            int checkInColumn = findHeaderColumn(header, "Check-In");
            int[] weightColumns = new int[WEIGHT_DATES.length];
            for (int index = 0; index < WEIGHT_DATES.length; index++) {
                String dateHeader = WEIGHT_DATES[index]
                        .format(WEIGHT_HEADER_DATE_FORMAT) + " Weight";
                weightColumns[index] = findHeaderColumn(header, dateHeader);
            }

            for (int rowIndex = FIRST_DATA_ROW; rowIndex <= roster.getLastRowNum(); rowIndex++) {
                Row existingRow = roster.getRow(rowIndex);
                if (existingRow == null) {
                    continue;
                }
                for (Cell cell : existingRow) {
                    cell.setBlank();
                }
            }

            int rowIndex = FIRST_DATA_ROW;
            for (CatRecord cat : cats) {
                Row row = roster.getRow(rowIndex);
                if (row == null) {
                    row = roster.createRow(rowIndex);
                }
                setText(row, locationColumn, cat.location);
                setText(row, nameColumn, cat.name);
                setText(row, codeColumn, cat.code);
                setText(row, chipColumn, cat.chip);
                setDate(row, checkInColumn, cat.checkInDate, workbook);
                for (int index = 0; index < WEIGHT_DATES.length; index++) {
                    BigDecimal weight = cat.weightsByDate.get(WEIGHT_DATES[index]);
                    if (weight == null) {
                        setText(row, weightColumns[index], "NA");
                    } else {
                        setDecimal(row, weightColumns[index], weight);
                    }
                }
                rowIndex++;
            }

            updateSummaryCatCount(roster, cats.size());
            roster.setAutoFilter(new CellRangeAddress(
                    FIRST_DATA_ROW - 1,
                    Math.max(FIRST_DATA_ROW - 1, rowIndex - 1),
                    0,
                    header.getLastCellNum() - 1));
            writeWorkbook(workbook, workbookPath);
        }
    }

    private static void updateSummaryCatCount(Sheet roster, int catCount) {
        Row summaryRow = roster.getRow(0);
        Cell summaryCell = summaryRow == null ? null : summaryRow.getCell(0);
        if (summaryCell == null) {
            throw new IllegalStateException("Workbook is missing the shelter-count summary in row 1.");
        }

        String summary = readText(summaryCell);
        String countPrefix = "There are ";
        int countStart = summary.indexOf(countPrefix);
        int countEnd = countStart < 0
                ? -1
                : summary.indexOf(" cats and", countStart + countPrefix.length());
        if (countEnd < 0) {
            throw new IllegalStateException(
                    "Workbook row 1 does not contain the expected shelter-count sentence.");
        }

        summaryCell.setCellValue(
                summary.substring(0, countStart + countPrefix.length())
                        + catCount
                        + summary.substring(countEnd));
    }

    private static int findHeaderColumn(Row header, String expectedHeader) {
        for (Cell cell : header) {
            if (expectedHeader.equalsIgnoreCase(readText(cell))) {
                return cell.getColumnIndex();
            }
        }
        throw new IllegalStateException(
                "Workbook roster is missing the '" + expectedHeader + "' column.");
    }

    public static void generateProblemWeightReport(Workbook workbook) {
        Sheet roster = workbook.getSheet(ROSTER_SHEET);
        if (roster == null) {
            throw new IllegalArgumentException("Workbook is missing the '" + ROSTER_SHEET + "' sheet.");
        }
        Sheet report = workbook.getSheet(REPORT_SHEET);
        if (report == null) {
            report = workbook.createSheet(REPORT_SHEET);
        }
        for (int rowIndex = report.getLastRowNum(); rowIndex > 0; rowIndex--) {
            Row oldRow = report.getRow(rowIndex);
            if (oldRow != null) {
                report.removeRow(oldRow);
            }
        }
        createProblemReport(report);

        int reportRowIndex = 1;
        for (int rowIndex = FIRST_DATA_ROW; rowIndex <= roster.getLastRowNum(); rowIndex++) {
            Row row = roster.getRow(rowIndex);
            if (row == null) {
                continue;
            }
            BigDecimal previous = null;
            BigDecimal current = null;
            for (int weightColumn : new int[] { 6, 9, 12 }) {
                BigDecimal weight = readDecimal(row.getCell(weightColumn));
                if (weight != null) {
                    previous = current;
                    current = weight;
                }
            }
            if (!isProblemWeight(previous, current)) {
                continue;
            }
            Row reportRow = report.createRow(reportRowIndex++);
            copyText(row, 1, reportRow, 0);
            copyText(row, 3, reportRow, 1);
            copyText(row, 2, reportRow, 2);
            copyCell(row, 6, reportRow, 3);
            copyCell(row, 9, reportRow, 4);
            copyCell(row, 12, reportRow, 5);
            reportRow.createCell(6).setCellValue(weightAlert(previous, current));
        }
        for (int column = 0; column < 7; column++) {
            report.autoSizeColumn(column);
        }
    }

    private static void createProblemReport(Sheet sheet) {
        String[] headers = {
                "Cat Name", "Chip #", "Code", "7/3/26 Weight",
                "8/1/26 Weight", "8/29/26 Weight", "Alert"
        };
        Row header = sheet.createRow(0);
        for (int column = 0; column < headers.length; column++) {
            header.createCell(column).setCellValue(headers[column]);
        }
    }

    public static void main(String[] args) throws IOException {
        if (args.length != 0 && !(args.length == 1 && "--roster".equals(args[0]))) {
            throw usageError();
        }
        syncShelterRoster(
                Path.of(DEFAULT_BLUE_WORKBOOK),
                Path.of(DEFAULT_PURPLE_WORKBOOK));
    }

    private static IllegalArgumentException usageError() {
        return new IllegalArgumentException(
                "Usage: weighday.WeighDayWorkflow [--roster]");
    }

    private static void setText(Row row, int column, String value) {
        if (value != null) {
            Cell cell = row.getCell(column);
            if (cell == null) {
                cell = row.createCell(column);
            }
            cell.setCellValue(value);
        }
    }

    private static void setDate(Row row, int column, LocalDate value, Workbook workbook) {
        if (value != null) {
            Cell cell = row.getCell(column);
            if (cell == null) {
                cell = row.createCell(column);
            }
            cell.setCellValue(java.sql.Date.valueOf(value));
            cell.setCellStyle(dateStyle(workbook));
        }
    }

    private static CellStyle dateStyle(Workbook workbook) {
        CellStyle style = workbook.createCellStyle();
        style.setDataFormat(workbook.createDataFormat().getFormat("m/d/yy"));
        return style;
    }

    private static void setDecimal(Row row, int column, BigDecimal value) {
        if (value != null) {
            Cell cell = row.getCell(column);
            if (cell == null) {
                cell = row.createCell(column);
            }
            cell.setCellValue(value.doubleValue());
            CellStyle style = row.getSheet().getWorkbook().createCellStyle();
            style.setDataFormat(row.getSheet().getWorkbook().createDataFormat().getFormat("0.00"));
            cell.setCellStyle(style);
        }
    }

    private static List<WeightRecord> latestWeights(List<WeightRecord> history, int limit) {
        List<WeightRecord> sorted = new ArrayList<>(history);
        sorted.sort(Comparator.comparing(record -> record.date));
        return tail(sorted, limit);
    }

    private static List<FleaTreatmentRecord> latestTreatments(
            List<FleaTreatmentRecord> history, int limit) {
        List<FleaTreatmentRecord> sorted = new ArrayList<>(history);
        sorted.sort(Comparator.comparing(record -> record.date));
        return tail(sorted, limit);
    }

    private static <T> List<T> tail(List<T> sorted, int limit) {
        return new ArrayList<>(sorted.subList(Math.max(0, sorted.size() - limit), sorted.size()));
    }

    private static FleaTreatmentRecord latestTreatment(List<FleaTreatmentRecord> history) {
        return history.stream().max(Comparator.comparing(record -> record.date)).orElse(null);
    }

    private static BigDecimal readDecimal(Cell cell) {
        return cell != null && cell.getCellType() == CellType.NUMERIC
                ? BigDecimal.valueOf(cell.getNumericCellValue())
                : null;
    }

    private static String readText(Cell cell) {
        return cell == null ? "" : cell.toString().trim();
    }

    private static String weightAlert(BigDecimal previous, BigDecimal current) {
        BigDecimal change = current.subtract(previous);
        return change.signum() < 0
                ? "Weight loss >= " + percentForDisplay(WEIGHT_LOSS_ALERT_PERCENT)
                : "Weight gain >= " + percentForDisplay(WEIGHT_LOSS_ALERT_PERCENT);
    }

    private static String percentForFormula(BigDecimal value) {
        return value.multiply(new BigDecimal("100")).stripTrailingZeros().toPlainString() + "%";
    }

    private static String percentForDisplay(BigDecimal value) {
        return value.multiply(new BigDecimal("100")).stripTrailingZeros().toPlainString() + "%";
    }

    private static void copyText(Row source, int sourceColumn, Row target, int targetColumn) {
        setText(target, targetColumn, readText(source.getCell(sourceColumn)));
    }

    private static void copyCell(Row source, int sourceColumn, Row target, int targetColumn) {
        Cell cell = source.getCell(sourceColumn);
        if (cell != null && cell.getCellType() == CellType.NUMERIC) {
            Cell copied = target.createCell(targetColumn);
            copied.setCellValue(cell.getNumericCellValue());
            if (DateUtil.isCellDateFormatted(cell)) {
                CellStyle dateStyle = target.getSheet().getWorkbook().createCellStyle();
                dateStyle.setDataFormat(
                        target.getSheet().getWorkbook().createDataFormat().getFormat("m/d/yy"));
                copied.setCellStyle(dateStyle);
            }
        } else if (cell != null && !readText(cell).isEmpty()) {
            target.createCell(targetColumn).setCellValue(readText(cell));
        }
    }

    private static void writeWorkbook(Workbook workbook, Path outputPath) throws IOException {
        Path parent = outputPath.toAbsolutePath().getParent();
        if (parent != null) {
            Files.createDirectories(parent);
        }
        try (FileOutputStream output = new FileOutputStream(outputPath.toFile())) {
            workbook.write(output);
        }
    }

    public enum FleaProduct {
        FRONTLINE("Frontline"),
        ADVANTAGE("Adv II");

        private final String label;

        FleaProduct(String label) {
            this.label = label;
        }

        public FleaProduct alternating() {
            return this == FRONTLINE ? ADVANTAGE : FRONTLINE;
        }
    }

    public static final class WeightRecord {
        private final BigDecimal pounds;
        private final LocalDate date;

        public WeightRecord(BigDecimal pounds, LocalDate date) {
            if (pounds == null || pounds.signum() <= 0 || date == null) {
                throw new IllegalArgumentException("A positive weight and its date are required.");
            }
            this.pounds = pounds;
            this.date = date;
        }
    }

    public static final class FleaTreatmentRecord {
        private final FleaProduct product;
        private final LocalDate date;

        public FleaTreatmentRecord(FleaProduct product, LocalDate date) {
            if (product == null || date == null) {
                throw new IllegalArgumentException("A flea product and its treatment date are required.");
            }
            this.product = product;
            this.date = date;
        }
    }

    public static final class CatRecord {
        private final String location;
        private final String name;
        private final String code;
        private final String chip;
        private LocalDate checkInDate;
        private final Map<LocalDate, BigDecimal> weightsByDate = new LinkedHashMap<>();
        private final List<WeightRecord> weights;
        private final List<FleaTreatmentRecord> treatments;

        public CatRecord(
                String location,
                String name,
                String code,
                LocalDate checkInDate,
                List<WeightRecord> weights,
                List<FleaTreatmentRecord> treatments) {
            this(location, name, code, "", checkInDate, weights, treatments);
        }

        public CatRecord(
                String location,
                String name,
                String code,
                String chip,
                LocalDate checkInDate,
                List<WeightRecord> weights,
                List<FleaTreatmentRecord> treatments) {
            if (name == null || name.trim().isEmpty() || code == null || code.trim().isEmpty()) {
                throw new IllegalArgumentException("Each cat needs a name and a shelter code.");
            }
            this.location = location == null ? "" : location;
            this.name = name;
            this.code = code;
            this.chip = chip == null ? "" : chip;
            this.checkInDate = checkInDate;
            this.weights = weights == null ? new ArrayList<>() : new ArrayList<>(weights);
            this.treatments = treatments == null ? new ArrayList<>() : new ArrayList<>(treatments);
        }
    }
}
