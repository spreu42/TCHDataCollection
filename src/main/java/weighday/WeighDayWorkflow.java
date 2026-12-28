package weighday;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellRangeAddressList;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.usermodel.XSSFRichTextString;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.Select;
import org.openqa.selenium.support.ui.WebDriverWait;

import helpers.SpreadsheetRowHelper;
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
import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.time.Duration;

public final class WeighDayWorkflow {
    public static final BigDecimal WEIGHT_LOSS_ALERT_PERCENT = new BigDecimal("0.05");
    public static final BigDecimal WEIGHT_GAIN_ALERT_OUNCES = new BigDecimal("7");
    public static final int MINIMUM_SHELTER_DAYS = 14;
    public static final String BLUE_ROSTER_SHEET = "Blue-Green-Q";
    public static final String PURPLE_ROSTER_SHEET = "Purple";
    public static final String ROSTER_SHEET = BLUE_ROSTER_SHEET;
    public static final String REPORT_SHEET = "Weight Trending";
    private static final int TRENDING_HEADER_ROW = 1;
    private static final int TRENDING_FIRST_DATA_ROW = 2;

    private static final String DEFAULT_WORKBOOK = "src/main/resources/Weigh-Day.xlsx";
    private static final String PRODUCTION_BASE_URL =
            "https://ishelter.ishelters.com";
    private static final int FIRST_DATA_ROW = 4;
    private static final DateTimeFormatter HISTORY_DATE_FORMAT =
            DateTimeFormatter.ofPattern("M/d/uuuu");
    private static final DateTimeFormatter HEADER_DATE_FORMAT =
            DateTimeFormatter.ofPattern("M/d/yy");
    private static final DateTimeFormatter DISPLAY_DATE_FORMAT =
            DateTimeFormatter.ofPattern("M/d/yyyy");
    private static final String OTHER_WEIGHT_HEADER = "Other last weight and date";
    private static final String DOSAGE_GUIDE_TEXT =
            "Advantage II: 0.23mL kitten <5 lb; 0.4 mL for 5-9 lb; 0.8 mL for 9lb+. "
                    + "Frontline 0.25mL kittens and cats up to 5 pounds, 0.5mL for cats 5 lb+";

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

    public static void syncShelterRoster(Path workbookPath) throws IOException {
        syncShelterRoster(workbookPath, LocalDate.now());
    }

    public static boolean isAlreadyBuiltForDate(Path workbookPath, LocalDate weighDay)
            throws IOException {
        if (workbookPath == null) {
            throw new IllegalArgumentException("A weigh-day workbook path is required.");
        }
        if (weighDay == null) {
            throw new IllegalArgumentException("A weigh-day date is required.");
        }
        return inspectWorkbook(workbookPath, weighDay).isAlreadyBuilt();
    }

    public static MigrationResult exportResultsToDCWorkbook(
            Path weighDayWorkbookPath,
            Path dcWorkbookPath) throws IOException {
        if (weighDayWorkbookPath == null || dcWorkbookPath == null) {
            throw new IllegalArgumentException(
                    "Both Weigh-Day and DCWorkbook paths are required.");
        }
        SpreadsheetRowHelper.ensureWorkbookClosed(weighDayWorkbookPath.toFile());
        SpreadsheetRowHelper.ensureWorkbookClosed(dcWorkbookPath.toFile());

        List<ExportedWeight> weightsToExport = new ArrayList<>();
        List<ExportedPrescription> prescriptionsToExport = new ArrayList<>();
        LocalDate weighDayDate;
        FleaProduct latestProduct;

        try (FileInputStream wdIn = new FileInputStream(weighDayWorkbookPath.toFile());
                Workbook wdWorkbook = new XSSFWorkbook(wdIn)) {
            SheetPlan blue = inspectSheet(wdWorkbook, BLUE_ROSTER_SHEET, LocalDate.MAX);
            SheetPlan purple = inspectSheet(wdWorkbook, PURPLE_ROSTER_SHEET, LocalDate.MAX);
            if (blue.latestGroup == null || purple.latestGroup == null) {
                throw new IllegalStateException(
                        "Weigh-Day.xlsx does not have any weigh-day columns yet.");
            }
            if (!sameDate(blue.latestWeighDay, purple.latestWeighDay)) {
                throw new IllegalStateException(
                        "The Blue-Green-Q and Purple tabs do not have matching weigh-day dates.");
            }
            weighDayDate = blue.latestWeighDay;
            latestProduct = blue.latestGroup.product;

            collectExportRows(wdWorkbook.getSheet(BLUE_ROSTER_SHEET), blue.latestGroup,
                    weightsToExport, prescriptionsToExport);
            collectExportRows(wdWorkbook.getSheet(PURPLE_ROSTER_SHEET), purple.latestGroup,
                    weightsToExport, prescriptionsToExport);
        }

        if (weightsToExport.isEmpty() && prescriptionsToExport.isEmpty()) {
            return new MigrationResult(0, 0, weighDayDate);
        }

        Workbook dcWorkbook;
        try (FileInputStream dcIn = new FileInputStream(dcWorkbookPath.toFile())) {
            dcWorkbook = new XSSFWorkbook(dcIn);
        }
        try (Workbook workbook = dcWorkbook) {
            Sheet medCheckSheet = workbook.getSheet("Medical Check-Up");
            if (medCheckSheet == null) {
                throw new IllegalStateException(
                        "DCWorkbook.xlsx is missing the 'Medical Check-Up' sheet.");
            }
            Sheet prescriptionsSheet = workbook.getSheet("Prescriptions");
            if (prescriptionsSheet == null) {
                throw new IllegalStateException(
                        "DCWorkbook.xlsx is missing the 'Prescriptions' sheet.");
            }

            int medRowIdx = findFirstEmptyRowIndex(medCheckSheet);
            for (ExportedWeight item : weightsToExport) {
                Row row = medCheckSheet.getRow(medRowIdx);
                if (row == null) {
                    row = medCheckSheet.createRow(medRowIdx);
                }
                setText(row, 0, item.catName);
                setText(row, 1, "Given");
                setDate(row, 2, item.date, workbook);
                setText(row, 8, item.weightWithUnits);
                medRowIdx++;
            }

            int rxRowIdx = findFirstEmptyRowIndex(prescriptionsSheet);
            for (ExportedPrescription item : prescriptionsToExport) {
                Row row = prescriptionsSheet.getRow(rxRowIdx);
                if (row == null) {
                    row = prescriptionsSheet.createRow(rxRowIdx);
                }
                setText(row, 0, item.catName);
                setText(row, 1, item.medication);
                setText(row, 2, "Topical");
                setText(row, 3, item.dose);
                setText(row, 4, "One Time");
                setDate(row, 6, item.dateGiven, workbook);
                rxRowIdx++;
            }

            writeWorkbook(workbook, dcWorkbookPath);
        }

        WeighDayHistoryStore.recordWeighDay(weighDayDate, latestProduct);
        return new MigrationResult(
                weightsToExport.size(), prescriptionsToExport.size(), weighDayDate);
    }

    private static void collectExportRows(
            Sheet sheet,
            TreatmentGroup group,
            List<ExportedWeight> weightsOut,
            List<ExportedPrescription> prescriptionsOut) {
        if (sheet == null || group == null) {
            return;
        }
        Row header = sheet.getRow(FIRST_DATA_ROW - 1);
        if (header == null) {
            return;
        }
        int nameCol = findHeaderColumn(header, "Cat Name");
        int doseCol = findHeaderColumn(header, "Recommended Dose");
        int lastRow = sheet.getLastRowNum();

        for (int rowIndex = FIRST_DATA_ROW; rowIndex <= lastRow; rowIndex++) {
            Row row = sheet.getRow(rowIndex);
            if (row == null) {
                continue;
            }
            String catName = readText(row.getCell(nameCol));
            if (catName.isEmpty()) {
                continue;
            }

            if (group.weightColumn >= 0) {
                String rawWeight = readText(row.getCell(group.weightColumn));
                if (!rawWeight.isEmpty()) {
                    weightsOut.add(new ExportedWeight(
                            catName, group.date, formatWeightWithUnits(rawWeight)));
                }
            }

            if (group.treatmentColumn >= 0 && group.product != null) {
                String marker = readText(row.getCell(group.treatmentColumn));
                String lowerMarker = marker.toLowerCase();

                boolean skipped = lowerMarker.startsWith("no") || lowerMarker.startsWith("skip");
                boolean given = !skipped && !marker.isEmpty();
                if (given) {
                    FleaProduct effectiveProduct = group.product;
                    if (lowerMarker.startsWith("give ")) {
                        FleaProduct parsed = parseFleaProduct(marker);
                        if (parsed != null) {
                            effectiveProduct = parsed;
                        }
                    }
                    String recommendedDose = readText(row.getCell(doseCol));
                    String rawDose = isNumericText(marker) ? marker : recommendedDose;
                    if (!rawDose.isEmpty()) {
                        prescriptionsOut.add(new ExportedPrescription(
                                catName,
                                toDcMedicationName(effectiveProduct),
                                formatDoseWithUnits(rawDose),
                                group.date));
                    }
                }
            }
        }
    }

    private static int findFirstEmptyRowIndex(Sheet sheet) {
        int lastNonBlank = 0;
        int lastRow = sheet.getLastRowNum();
        for (int r = 1; r <= lastRow; r++) {
            Row row = sheet.getRow(r);
            if (row == null) {
                continue;
            }
            for (Cell cell : row) {
                if (!readText(cell).isEmpty()) {
                    lastNonBlank = r;
                    break;
                }
            }
        }
        return lastNonBlank + 1;
    }

    private static LocalDate readOptionalDateCell(Cell cell) {
        if (cell == null || cell.getCellType() == CellType.BLANK) {
            return null;
        }
        if (cell.getCellType() == CellType.NUMERIC && DateUtil.isCellDateFormatted(cell)) {
            return cell.getLocalDateTimeCellValue().toLocalDate();
        }
        String text = readText(cell);
        if (text.isEmpty()) {
            return null;
        }
        try {
            return LocalDate.parse(text, HEADER_DATE_FORMAT);
        } catch (DateTimeParseException ignored) {
            try {
                return LocalDate.parse(text, HISTORY_DATE_FORMAT);
            } catch (DateTimeParseException ignored2) {
                return null;
            }
        }
    }

    private static String formatWeightWithUnits(String rawWeight) {
        String trimmed = rawWeight.trim();
        String lower = trimmed.toLowerCase();
        if (lower.contains("lb") || lower.contains("oz")) {
            return trimmed;
        }
        return trimmed + " lb";
    }

    private static String formatDoseWithUnits(String rawDose) {
        String trimmed = rawDose.trim();
        if (trimmed.toLowerCase().contains("ml")) {
            return trimmed;
        }
        return trimmed + " ml";
    }

    private static boolean isNumericText(String value) {
        if (value == null || value.isBlank()) {
            return false;
        }
        return value.trim().matches("\\d+(\\.\\d+)?");
    }

    private static String toDcMedicationName(FleaProduct product) {
        if (product == FleaProduct.ADVANTAGE) {
            return "Advantage II";
        }
        if (product == FleaProduct.FRONTLINE) {
            return "Frontline Plus";
        }
        throw new IllegalArgumentException("Unsupported flea product for DCWorkbook: " + product);
    }

    public static final class MigrationResult {
        private final int medicalCheckUpCount;
        private final int prescriptionCount;
        private final LocalDate weighDayDate;

        public MigrationResult(
                int medicalCheckUpCount, int prescriptionCount, LocalDate weighDayDate) {
            this.medicalCheckUpCount = medicalCheckUpCount;
            this.prescriptionCount = prescriptionCount;
            this.weighDayDate = weighDayDate;
        }

        public int getMedicalCheckUpCount() {
            return medicalCheckUpCount;
        }

        public int getPrescriptionCount() {
            return prescriptionCount;
        }

        public LocalDate getWeighDayDate() {
            return weighDayDate;
        }
    }

    private static final class ExportedWeight {
        private final String catName;
        private final LocalDate date;
        private final String weightWithUnits;

        private ExportedWeight(String catName, LocalDate date, String weightWithUnits) {
            this.catName = catName;
            this.date = date;
            this.weightWithUnits = weightWithUnits;
        }
    }

    private static final class ExportedPrescription {
        private final String catName;
        private final String medication;
        private final String dose;
        private final LocalDate dateGiven;

        private ExportedPrescription(
                String catName, String medication, String dose, LocalDate dateGiven) {
            this.catName = catName;
            this.medication = medication;
            this.dose = dose;
            this.dateGiven = dateGiven;
        }
    }

    public static void syncShelterRoster(Path workbookPath, LocalDate weighDay) throws IOException {
        if (workbookPath == null) {
            throw new IllegalArgumentException("A weigh-day workbook path is required.");
        }
        if (weighDay == null) {
            throw new IllegalArgumentException("A weigh-day date is required.");
        }

        RunPlan runPlan = inspectWorkbook(workbookPath, weighDay);
        if (runPlan.isAlreadyBuilt() && LocalDate.now().isAfter(weighDay)) {
            System.out.println("Weigh-Day workbook " + workbookPath.toAbsolutePath()
                    + " is already built for past weigh day "
                    + weighDay.format(DISPLAY_DATE_FORMAT) + "; skipping rebuild.");
            return;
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

                CatRecord cat = new CatRecord(subLocation, name, code, chip);
                if (purple) {
                    purpleCats.add(cat);
                } else {
                    blueCats.add(cat);
                }
            }

            populateCatHistory(driver, blueCats, "Blue-Green-Q", runPlan);
            populateCatHistory(driver, purpleCats, "Purple", runPlan);
        } finally {
            driver.quit();
        }

        Comparator<CatRecord> byLocation = Comparator
                .comparing((CatRecord cat) -> cat.location, WeighDayWorkflow::compareNatural)
                .thenComparing(cat -> cat.name, WeighDayWorkflow::compareNatural);
        blueCats.sort(byLocation);
        purpleCats.sort(byLocation);

        updateRosterWorkbook(blueCats, purpleCats, workbookPath, runPlan);
        System.out.println("Updated " + workbookPath.toAbsolutePath()
                + ": " + BLUE_ROSTER_SHEET + " (" + blueCats.size() + " cats), "
                + PURPLE_ROSTER_SHEET + " (" + purpleCats.size() + " cats); "
                + runPlan.product.label + " treatment group for "
                + weighDay.format(DISPLAY_DATE_FORMAT));
    }

    private static int compareNatural(String a, String b) {
        String s1 = a == null ? "" : a;
        String s2 = b == null ? "" : b;
        int i = 0;
        int j = 0;
        while (i < s1.length() && j < s2.length()) {
            char c1 = s1.charAt(i);
            char c2 = s2.charAt(j);
            if (Character.isDigit(c1) && Character.isDigit(c2)) {
                int start1 = i;
                while (i < s1.length() && Character.isDigit(s1.charAt(i))) {
                    i++;
                }
                int start2 = j;
                while (j < s2.length() && Character.isDigit(s2.charAt(j))) {
                    j++;
                }
                String num1 = s1.substring(start1, i).replaceFirst("^0+(?!$)", "");
                String num2 = s2.substring(start2, j).replaceFirst("^0+(?!$)", "");
                int cmp = Integer.compare(num1.length(), num2.length());
                if (cmp == 0) {
                    cmp = num1.compareTo(num2);
                }
                if (cmp != 0) {
                    return cmp;
                }
            } else {
                int cmp = Character.compare(
                        Character.toLowerCase(c1), Character.toLowerCase(c2));
                if (cmp != 0) {
                    return cmp;
                }
                i++;
                j++;
            }
        }
        return Integer.compare(s1.length() - i, s2.length() - j);
    }

    private static void populateCatHistory(
            WebDriver driver, List<CatRecord> cats, String workbookName, RunPlan runPlan) {
        for (int index = 0; index < cats.size(); index++) {
            CatRecord cat = cats.get(index);
            driver.get(PRODUCTION_BASE_URL + "/as/");
            String sourceCell = workbookName + " row " + (FIRST_DATA_ROW + index + 1);
            WorkflowSupport.openAnimalFromSearch(driver, cat.name, sourceCell);
            cat.allergyBanner = readAllergyBanner(driver);
            readMedicalHistory(driver, cat);
            SheetPlan sheetPlan = runPlan.sheetPlan(workbookName);
            applyTreatmentPlan(cat, runPlan.previousWeightFor(cat.code),
                    sheetPlan.latestWeighDay, runPlan.product, runPlan.weighDay);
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
        List<WebElement> dateCells = driver.findElements(
                By.cssSelector("table.sortable tbody td[data-label='Check-In Date']"));
        for (WebElement dateCell : dateCells) {
            String dateText = dateCell.getText().trim();
            if (dateText.isEmpty()) {
                continue;
            }
            LocalDate date = parseHistoryDate(dateText, "Check-In Date for cat '" + catName + "'");
            if (latestDate == null || date.isAfter(latestDate)) {
                latestDate = date;
            }
        }
        return latestDate;
    }

    private static String readAllergyBanner(WebDriver driver) {
        List<WebElement> alerts = driver.findElements(By.cssSelector("#alert"));
        for (WebElement alert : alerts) {
            String text = alert.getText().trim();
            String normalized = text.toLowerCase();
            if (normalized.contains("frontline") || normalized.contains("advantage")) {
                return text;
            }
        }
        return "";
    }

    private static void returnToAnimalProfile(WebDriver driver) {
        WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(15));
        wait.until(ExpectedConditions.elementToBeClickable(
                By.cssSelector("a[href*='/ap/profile.php?id=']"))).click();
        wait.until(ExpectedConditions.elementToBeClickable(
                By.cssSelector("a[href^='medHist.php?id=']")));
    }

    private static void readMedicalHistory(WebDriver driver, CatRecord cat) {
        WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(15));
        wait.until(ExpectedConditions.elementToBeClickable(
                By.cssSelector("a[href^='medHist.php?id=']"))).click();
        wait.until(ExpectedConditions.urlContains("medHist.php?id="));
        wait.until(ExpectedConditions.presenceOfElementLocated(
                By.cssSelector("body")));

        WebElement checkUps = findHistoryTable(driver, "Check-Ups");
        if (checkUps != null) {
            for (WebElement row : checkUps.findElements(By.cssSelector("tbody tr"))) {
                List<WebElement> cells = row.findElements(By.cssSelector("td"));
                if (cells.size() < 4) {
                    continue;
                }
                String dateText = cells.get(1).getText().trim();
                String weightText = cells.get(3).getText().trim();
                if (dateText.isEmpty() || weightText.isEmpty()) {
                    continue;
                }
                LocalDate date = parseHistoryDate(dateText,
                        "Medical Check-Up date for cat '" + cat.name + "'");
                BigDecimal weight = parseWeight(weightText, cat.name);
                if (weight != null) {
                    WeightRecord record = new WeightRecord(weight, date);
                    cat.medicalWeights.add(record);
                    if (cat.latestMedicalWeight == null
                            || date.isAfter(cat.latestMedicalWeight.date)) {
                        cat.latestMedicalWeight = record;
                    }
                }
            }
        }

        WebElement medications = findHistoryTable(driver, "Medications");
        if (medications != null) {
            for (WebElement row : medications.findElements(By.cssSelector("tbody tr"))) {
                List<WebElement> cells = row.findElements(By.cssSelector("td"));
                if (cells.size() < 3) {
                    continue;
                }
                String givenDate = cells.get(1).getText().trim();
                if (givenDate.isEmpty()) {
                    continue;
                }
                FleaProduct product = parseFleaProduct(cells.get(2).getText());
                if (product == null) {
                    continue;
                }
                LocalDate date = parseHistoryDate(givenDate,
                        "Medication Given date for cat '" + cat.name + "'");
                String dose = cells.size() >= 4 ? cells.get(3).getText().trim() : "";
                FleaTreatmentRecord record = new FleaTreatmentRecord(product, date, dose);
                cat.fleaTreatments.add(record);
                if (cat.latestFleaTreatment == null
                        || date.isAfter(cat.latestFleaTreatment.date)) {
                    cat.latestFleaTreatment = record;
                }
            }
        }
    }

    private static WebElement findHistoryTable(WebDriver driver, String heading) {
        List<WebElement> tables = driver.findElements(By.xpath(
                "//*[self::h1 or self::h2 or self::h3 or self::h4 or self::h5]"
                        + "[normalize-space()='" + heading + "']/following::table[1]"));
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
        String expectedColumn = "Check-Ups".equals(heading) ? "weight" : "medication";
        return headerText.contains("given") && headerText.contains(expectedColumn)
                ? tables.get(0)
                : null;
    }

    private static LocalDate parseHistoryDate(String value, String context) {
        try {
            return LocalDate.parse(value, HISTORY_DATE_FORMAT);
        } catch (DateTimeParseException e) {
            try {
                return LocalDate.parse(value, HEADER_DATE_FORMAT);
            } catch (DateTimeParseException secondError) {
                secondError.addSuppressed(e);
                throw new IllegalStateException(
                        "Could not parse date '" + value + "' in " + context + ".", secondError);
            }
        }
    }

    private static BigDecimal parseWeight(String value, String catName) {
        String normalized = value.trim().toLowerCase();
        try {
            int poundsIndex = normalized.indexOf("lb");
            int ouncesIndex = normalized.indexOf("oz");
            BigDecimal weight;
            if (poundsIndex >= 0) {
                weight = parseNumericPart(normalized.substring(0, poundsIndex));
                if (weight == null) {
                    return null;
                }
                if (ouncesIndex > poundsIndex) {
                    BigDecimal ounces = parseNumericPart(
                            normalized.substring(poundsIndex + 2, ouncesIndex));
                    if (ounces != null) {
                        weight = weight.add(ounces.divide(
                                new BigDecimal("16"), 4, RoundingMode.HALF_UP));
                    }
                }
            } else if (ouncesIndex >= 0) {
                BigDecimal ounces = parseNumericPart(normalized.substring(0, ouncesIndex));
                weight = ounces == null ? null
                        : ounces.divide(new BigDecimal("16"), 4, RoundingMode.HALF_UP);
            } else {
                weight = parseNumericPart(normalized);
            }
            return weight != null && weight.signum() > 0 ? weight : null;
        } catch (NumberFormatException e) {
            throw new IllegalStateException(
                    "Could not parse medical weight '" + value + "' for cat '" + catName + "'.", e);
        }
    }

    private static BigDecimal parseNumericPart(String value) {
        String numeric = value.replaceAll("[^0-9.]", "");
        return numeric.isEmpty() ? null : new BigDecimal(numeric);
    }

    private static FleaProduct parseFleaProduct(String value) {
        String normalized = value == null ? "" : value.toLowerCase();
        if (normalized.contains("bravecto")) {
            return FleaProduct.BRAVECTO;
        }
        if (normalized.contains("frontline")) {
            return FleaProduct.FRONTLINE;
        }
        if (normalized.contains("advantage") || normalized.contains("adv ii")) {
            return FleaProduct.ADVANTAGE;
        }
        return null;
    }

    private static void applyTreatmentPlan(
            CatRecord cat,
            WeightRecord previousWeighDayWeight,
            LocalDate previousWeighDay,
            FleaProduct product,
            LocalDate weighDay) {
        FleaProduct effectiveProduct = product;
        if (!cat.allergyBanner.isEmpty()) {
            String lowerAllergy = cat.allergyBanner.toLowerCase();
            boolean allergicFrontline = lowerAllergy.contains("frontline");
            boolean allergicAdvantage = lowerAllergy.contains("advantage");
            if ((allergicFrontline && allergicAdvantage) || (!allergicFrontline && !allergicAdvantage)) {
                cat.treatmentMarker = "No - Allergy to " + formatAllergyMedication(cat.allergyBanner);
                return;
            }
            if ((product == FleaProduct.FRONTLINE && allergicFrontline)
                    || (product == FleaProduct.ADVANTAGE && allergicAdvantage)) {
                effectiveProduct = product.alternating();
                cat.usesAlternateProduct = true;
            }
        }

        FleaTreatmentRecord activeTreatment = findActiveFleaTreatment(cat.fleaTreatments, weighDay);
        if (activeTreatment != null) {
            cat.treatmentMarker = "Skip - " + activeTreatment.product.label
                    + " given on " + activeTreatment.date.format(DISPLAY_DATE_FORMAT);
            return;
        }

        WeightRecord doseWeight = previousWeighDayWeight;
        if (cat.latestMedicalWeight != null
                && (previousWeighDayWeight == null
                        || cat.latestMedicalWeight.date.isAfter(previousWeighDayWeight.date))) {
            doseWeight = cat.latestMedicalWeight;
        }
        if (doseWeight == null) {
            cat.doseUnavailable = true;
            return;
        }

        cat.dose = doseFor(effectiveProduct, doseWeight.pounds);
        if (cat.usesAlternateProduct) {
            cat.treatmentMarker = "Give " + effectiveProduct.label
                    + " (Allergy to " + formatAllergyMedication(cat.allergyBanner) + ")";
        }
    }

    private static FleaTreatmentRecord findActiveFleaTreatment(
            List<FleaTreatmentRecord> treatments, LocalDate weighDay) {
        FleaTreatmentRecord best = null;
        LocalDate bestExpiry = null;
        for (FleaTreatmentRecord record : treatments) {
            LocalDate expiry = record.product == FleaProduct.BRAVECTO
                    ? record.date.plusMonths(3)
                    : record.date.plusWeeks(2);
            if (expiry.isAfter(weighDay)
                    && (bestExpiry == null || expiry.isAfter(bestExpiry))) {
                best = record;
                bestExpiry = expiry;
            }
        }
        return best;
    }

    private static String formatAllergyMedication(String allergyBanner) {
        String lower = allergyBanner.toLowerCase();
        boolean frontline = lower.contains("frontline");
        boolean advantage = lower.contains("advantage");
        if (frontline && advantage) {
            return "Frontline, Advantage";
        }
        if (frontline) {
            return "Frontline";
        }
        if (advantage) {
            return "Advantage";
        }
        return allergyBanner.trim();
    }

    private static BigDecimal doseFor(FleaProduct product, BigDecimal pounds) {
        if (product == FleaProduct.ADVANTAGE) {
            if (pounds.compareTo(new BigDecimal("5")) < 0) {
                return new BigDecimal("0.23");
            }
            if (pounds.compareTo(new BigDecimal("9")) < 0) {
                return new BigDecimal("0.4");
            }
            return new BigDecimal("0.8");
        }
        if (product == FleaProduct.FRONTLINE) {
            return pounds.compareTo(new BigDecimal("5")) <= 0
                    ? new BigDecimal("0.25")
                    : new BigDecimal("0.5");
        }
        throw new IllegalArgumentException("No dose schedule is defined for " + product + ".");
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

    private static RunPlan inspectWorkbook(Path workbookPath, LocalDate weighDay)
            throws IOException {
        try (FileInputStream input = new FileInputStream(workbookPath.toFile());
                Workbook workbook = new XSSFWorkbook(input)) {
            SheetPlan blue = inspectSheet(workbook, BLUE_ROSTER_SHEET, weighDay);
            SheetPlan purple = inspectSheet(workbook, PURPLE_ROSTER_SHEET, weighDay);
            if (!sameDate(blue.latestWeighDay, purple.latestWeighDay)) {
                throw new IllegalStateException(
                        "The Blue-Green-Q and Purple tabs do not have matching weigh-day dates.");
            }
            if ((blue.latestGroup == null) != (purple.latestGroup == null)
                    || (blue.latestGroup != null
                            && blue.latestGroup.product != purple.latestGroup.product)) {
                throw new IllegalStateException(
                        "The most recent treatment products differ between roster tabs.");
            }
            if (blue.latestGroup != null && blue.latestGroup.product == null) {
                throw new IllegalStateException(
                        "Could not determine the most recent treatment product.");
            }
            if (blue.latestWeighDay != null && weighDay.isBefore(blue.latestWeighDay)) {
                throw new IllegalStateException(
                        "The weigh-day date cannot be earlier than the workbook's latest weigh day.");
            }

            boolean blueHasCurrentGroup = blue.runGroup != null;
            boolean purpleHasCurrentGroup = purple.runGroup != null;
            if (blueHasCurrentGroup != purpleHasCurrentGroup) {
                throw new IllegalStateException(
                        "Only one roster tab has a treatment group for " + weighDay + ".");
            }

            FleaProduct product;
            if (blueHasCurrentGroup) {
                if (blue.runGroup.product != purple.runGroup.product) {
                    throw new IllegalStateException(
                            "The current treatment products differ between roster tabs.");
                }
                product = blue.runGroup.product;
                if (product == FleaProduct.BRAVECTO) {
                    throw new IllegalStateException(
                            "Bravecto does not have a configured weigh-day dose schedule.");
                }
                blue.runGroupAlreadyExisted = true;
                purple.runGroupAlreadyExisted = true;
            } else {
                FleaProduct previousProduct = blue.latestGroup == null
                        ? null
                        : blue.latestGroup.product;
                Map.Entry<LocalDate, FleaProduct> recordedPrior =
                        WeighDayHistoryStore.loadHistory().floorEntry(weighDay.minusDays(1));
                if (recordedPrior != null && (blue.latestWeighDay == null
                        || !recordedPrior.getKey().isBefore(blue.latestWeighDay))) {
                    previousProduct = recordedPrior.getValue();
                }
                product = previousProduct == null
                        ? FleaProduct.ADVANTAGE
                        : previousProduct.alternating();
            }
            return new RunPlan(weighDay, product, blue, purple);
        }
    }

    private static SheetPlan inspectSheet(
            Workbook workbook, String sheetName, LocalDate weighDay) {
        Sheet sheet = workbook.getSheet(sheetName);
        if (sheet == null) {
            throw new IllegalStateException("Workbook is missing the '" + sheetName + "' sheet.");
        }
        Row header = sheet.getRow(FIRST_DATA_ROW - 1);
        if (header == null) {
            throw new IllegalStateException(
                    "Workbook is missing its roster header row on sheet '" + sheetName + "'.");
        }

        int codeColumn = findHeaderColumn(header, "Code");
        int otherWeightColumn = findOptionalHeaderColumn(header, OTHER_WEIGHT_HEADER);
        List<TreatmentGroup> groups = new ArrayList<>();
        for (Cell cell : header) {
            LocalDate date = parseWeightHeader(readText(cell));
            if (date != null) {
                groups.add(readTreatmentGroup(header, date, cell.getColumnIndex()));
            }
        }
        for (TreatmentGroup group : groups) {
            group.otherWeightColumn = otherWeightColumn;
        }
        groups.sort(Comparator.comparing(group -> group.date));
        TreatmentGroup latestGroup = groups.isEmpty() ? null : groups.get(groups.size() - 1);
        LocalDate latestWeighDay = latestGroup == null ? null : latestGroup.date;

        TreatmentGroup runGroup = null;
        for (TreatmentGroup group : groups) {
            if (group.date.equals(weighDay)) {
                if (!group.isComplete()) {
                    throw new IllegalStateException(
                            "The current weigh-day group on '" + sheetName
                                    + "' is missing one or more treatment columns.");
                }
                runGroup = group;
            }
        }

        Map<String, WeightRecord> previousWeights = new LinkedHashMap<>();
        DataFormatter formatter = new DataFormatter();
        for (int rowIndex = FIRST_DATA_ROW; rowIndex <= sheet.getLastRowNum(); rowIndex++) {
            Row row = sheet.getRow(rowIndex);
            if (row == null) {
                continue;
            }
            String code = formatter.formatCellValue(row.getCell(codeColumn)).trim();
            if (code.isEmpty()) {
                continue;
            }
            WeightRecord latestWeight = null;
            for (TreatmentGroup group : groups) {
                if (group.date.isBefore(weighDay)) {
                    BigDecimal pounds = readDecimal(row.getCell(group.weightColumn));
                    if (pounds != null && (latestWeight == null
                            || group.date.isAfter(latestWeight.date))) {
                        latestWeight = new WeightRecord(pounds, group.date);
                    }
                }
            }
            if (latestWeight != null) {
                previousWeights.put(code, latestWeight);
            }
        }

        Set<LocalDate> weighDayDates = new HashSet<>();
        for (TreatmentGroup group : groups) {
            weighDayDates.add(group.date);
        }
        return new SheetPlan(sheetName, latestWeighDay, latestGroup, runGroup,
                otherWeightColumn, previousWeights, groups, weighDayDates);
    }

    private static TreatmentGroup readTreatmentGroup(Row header, LocalDate date, int weightColumn) {
        int treatmentColumn = -1;
        FleaProduct product = null;
        int scanEnd = Math.min(header.getLastCellNum(), weightColumn + 2);
        for (int column = weightColumn + 1; column < scanEnd; column++) {
            String value = readText(header.getCell(column));
            FleaProduct candidate = parseFleaProduct(value);
            if (candidate != null && treatmentColumn < 0) {
                product = candidate;
                treatmentColumn = column;
            }
        }
        return new TreatmentGroup(date, weightColumn, -1, treatmentColumn, product);
    }

    private static LocalDate parseWeightHeader(String value) {
        if (value == null || !value.endsWith(" Weight")) {
            return null;
        }
        String dateText = value.substring(0, value.length() - " Weight".length()).trim();
        try {
            return LocalDate.parse(dateText, HEADER_DATE_FORMAT);
        } catch (DateTimeParseException ignored) {
            try {
                return LocalDate.parse(dateText, HISTORY_DATE_FORMAT);
            } catch (DateTimeParseException ignoredAgain) {
                throw new IllegalStateException(
                        "Could not parse weigh-day column header date: " + value);
            }
        }
    }

    private static boolean sameDate(LocalDate first, LocalDate second) {
        return first == null ? second == null : first.equals(second);
    }

    private static void updateRosterWorkbook(
            List<CatRecord> blueCats,
            List<CatRecord> purpleCats,
            Path workbookPath,
            RunPlan runPlan)
            throws IOException {
        Workbook loadedWorkbook;
        try (FileInputStream input = new FileInputStream(workbookPath.toFile())) {
            loadedWorkbook = new XSSFWorkbook(input);
        }
        try (Workbook workbook = loadedWorkbook) {
            Sheet blueSheet = workbook.getSheet(BLUE_ROSTER_SHEET);
            Sheet purpleSheet = workbook.getSheet(PURPLE_ROSTER_SHEET);
            Map<String, List<MovedCell>> movedFromBlue = extractMovedRows(
                    blueSheet, purpleCats);
            Map<String, List<MovedCell>> movedFromPurple = extractMovedRows(
                    purpleSheet, blueCats);

            SheetStats blueStats = updateRosterSheet(workbook, runPlan.sheetPlan(BLUE_ROSTER_SHEET),
                    blueCats, runPlan, movedFromPurple);
            SheetStats purpleStats = updateRosterSheet(workbook, runPlan.sheetPlan(PURPLE_ROSTER_SHEET),
                    purpleCats, runPlan, movedFromBlue);
            updateSummaries(workbook, blueSheet, purpleSheet,
                    blueCats, purpleCats, blueStats, purpleStats, runPlan);
            updateWeightTrendingSheet(workbook, blueSheet, purpleSheet,
                    blueCats, purpleCats, runPlan);
            writeWorkbook(workbook, workbookPath);
        }
    }

    private static Map<String, List<MovedCell>> extractMovedRows(
            Sheet sourceSheet,
            List<CatRecord> targetSheetCats) {
        Map<String, List<MovedCell>> moved = new LinkedHashMap<>();
        if (sourceSheet == null || targetSheetCats.isEmpty()) {
            return moved;
        }
        Row header = sourceSheet.getRow(FIRST_DATA_ROW - 1);
        if (header == null) {
            return moved;
        }
        int codeColumn = findHeaderColumn(header, "Code");
        Set<String> targetCodes = new HashSet<>();
        for (CatRecord cat : targetSheetCats) {
            targetCodes.add(cat.code);
        }

        DataFormatter formatter = new DataFormatter();
        int lastRow = sourceSheet.getLastRowNum();
        Map<String, Integer> headerOccurrences = new LinkedHashMap<>();
        int headerColCount = header.getLastCellNum();
        int[] occurrenceByCol = new int[Math.max(0, headerColCount)];
        for (int col = 0; col < headerColCount; col++) {
            String headerName = readText(header.getCell(col));
            if (!headerName.isEmpty()) {
                int occ = headerOccurrences.getOrDefault(headerName, 0);
                occurrenceByCol[col] = occ;
                headerOccurrences.put(headerName, occ + 1);
            }
        }
        for (int rowIndex = FIRST_DATA_ROW; rowIndex <= lastRow; rowIndex++) {
            Row row = sourceSheet.getRow(rowIndex);
            if (row == null) {
                continue;
            }
            String code = formatter.formatCellValue(row.getCell(codeColumn)).trim();
            if (code.isEmpty() || !targetCodes.contains(code)) {
                continue;
            }
            List<MovedCell> cells = new ArrayList<>();
            for (int col = 0; col < headerColCount; col++) {
                String headerName = readText(header.getCell(col));
                Cell cell = row.getCell(col);
                if (headerName.isEmpty() || cell == null || cell.getCellType() == CellType.BLANK) {
                    continue;
                }
                cells.add(MovedCell.from(col, headerName, occurrenceByCol[col], cell));
            }
            moved.put(code, cells);
        }
        return moved;
    }

    private static SheetStats updateRosterSheet(
            Workbook workbook,
            SheetPlan sheetPlan,
            List<CatRecord> cats,
            RunPlan runPlan,
            Map<String, List<MovedCell>> movedInRows) {
        String sheetName = sheetPlan.sheetName;
        Sheet roster = workbook.getSheet(sheetName);
        if (roster == null) {
            throw new IllegalStateException(
                    "Workbook is missing the '" + sheetName + "' sheet.");
        }

        Row header = roster.getRow(FIRST_DATA_ROW - 1);
        if (header == null) {
            throw new IllegalStateException(
                    "Workbook is missing its roster header row on sheet '" + sheetName + "'.");
        }
        int locationColumn = findHeaderColumn(header, "Location");
        int nameColumn = findHeaderColumn(header, "Cat Name");
        int codeColumn = findHeaderColumn(header, "Code");
        int chipColumn = findHeaderColumn(header, "Chip #");
        int recommendedDoseColumn = findHeaderColumn(header, "Recommended Dose");
        int notesColumn = findOptionalHeaderColumn(header, "Notes");
        if (notesColumn < 0 && cats.stream().anyMatch(cat -> !cat.allergyBanner.isEmpty())) {
            throw new IllegalStateException(
                    "Workbook sheet '" + sheetName + "' is missing the Notes column.");
        }

        Map<String, Integer> existingRows = new LinkedHashMap<>();
        Set<String> currentCodes = new HashSet<>();
        for (CatRecord cat : cats) {
            if (!currentCodes.add(cat.code)) {
                throw new IllegalStateException(
                        "The active-animal list contains duplicate cat code " + cat.code + ".");
            }
        }
        DataFormatter formatter = new DataFormatter();
        int previousLastRow = roster.getLastRowNum();
        for (int rowIndex = FIRST_DATA_ROW; rowIndex <= previousLastRow; rowIndex++) {
            Row existingRow = roster.getRow(rowIndex);
            if (existingRow == null) {
                continue;
            }
            String existingCode = formatter.formatCellValue(existingRow.getCell(codeColumn)).trim();
            if (existingCode.isEmpty() || !currentCodes.contains(existingCode)) {
                clearRowContents(existingRow);
            } else if (existingRows.put(existingCode, rowIndex) != null) {
                throw new IllegalStateException(
                        "Workbook sheet '" + sheetName + "' contains duplicate cat code "
                                + existingCode + ".");
            }
        }
        int nextRowIndex = compactRosterRows(roster, FIRST_DATA_ROW, previousLastRow,
                codeColumn, formatter, existingRows);

        java.util.NavigableMap<LocalDate, FleaProduct> recordedHistory =
                WeighDayHistoryStore.loadHistory();
        for (Map.Entry<LocalDate, FleaProduct> entry : recordedHistory.entrySet()) {
            LocalDate histDate = entry.getKey();
            if (!histDate.isBefore(runPlan.weighDay) || sheetPlan.weighDayDates.contains(histDate)) {
                continue;
            }
            int fallbackInsert = sheetPlan.otherWeightColumn >= 0
                    ? sheetPlan.otherWeightColumn
                    : recommendedDoseColumn;
            int insertAt = findChronologicalInsertColumn(sheetPlan.groups, histDate, fallbackInsert);
            shiftColumnsRight(roster, insertAt, 2);
            recommendedDoseColumn += 2;
            if (notesColumn >= insertAt) {
                notesColumn += 2;
            }
            if (sheetPlan.otherWeightColumn >= insertAt) {
                sheetPlan.otherWeightColumn += 2;
            }
            shiftTreatmentGroupColumns(sheetPlan.groups, insertAt, 2);
            TreatmentGroup histGroup = insertTreatmentGroup(
                    roster, header, insertAt, histDate, entry.getValue());
            sheetPlan.groups.add(histGroup);
            sheetPlan.weighDayDates.add(histDate);
        }

        if (sheetPlan.otherWeightColumn < 0) {
            int insertAt = recommendedDoseColumn;
            shiftColumnsRight(roster, insertAt, 1);
            recommendedDoseColumn += 1;
            if (notesColumn >= insertAt) {
                notesColumn += 1;
            }
            sheetPlan.otherWeightColumn = insertOtherWeightColumn(header, insertAt);
        }
        TreatmentGroup group = sheetPlan.runGroup;
        if (group == null) {
            int insertAt = recommendedDoseColumn;
            shiftColumnsRight(roster, insertAt, 2);
            recommendedDoseColumn += 2;
            if (notesColumn >= insertAt) {
                notesColumn += 2;
            }
            if (sheetPlan.otherWeightColumn >= insertAt) {
                sheetPlan.otherWeightColumn += 2;
            }
            group = insertTreatmentGroup(roster, header, insertAt, runPlan.weighDay, runPlan.product);
            sheetPlan.runGroup = group;
            sheetPlan.groups.add(group);
        }
        hideOlderWeighDayGroups(roster, sheetPlan.groups);
        group.otherWeightColumn = sheetPlan.otherWeightColumn;
        Map<Character, Font> locationFonts = createLocationFonts(workbook);
        Map<String, CellStyle> locationStyles = new LinkedHashMap<>();
        Map<String, Integer> doseCounts = new LinkedHashMap<>();
        Map<String, Integer> alternateDoseCounts = new LinkedHashMap<>();
        int doseUnavailableCount = 0;
        int lastRosterRow = FIRST_DATA_ROW - 1;

        for (CatRecord cat : cats) {
            Integer existingRowIndex = existingRows.get(cat.code);
            int rowIndex = existingRowIndex != null ? existingRowIndex : nextRowIndex++;
            Row row = roster.getRow(rowIndex);
            if (row == null) {
                row = roster.createRow(rowIndex);
                copyRowStyles(roster.getRow(FIRST_DATA_ROW), row, header.getLastCellNum());
            }
            List<MovedCell> movedCells = existingRowIndex == null ? movedInRows.get(cat.code) : null;
            if (movedCells != null) {
                applyMovedCells(workbook, header, row, movedCells);
            }
            clearCell(row, locationColumn);
            clearCell(row, nameColumn);
            clearCell(row, codeColumn);
            clearCell(row, chipColumn);
            clearCell(row, recommendedDoseColumn);
            setText(row, locationColumn, cat.location);
            setLocationFont(workbook, row.getCell(locationColumn), cat.location,
                    locationFonts, locationStyles);
            setText(row, nameColumn, cat.name);
            setText(row, codeColumn, cat.code);
            setText(row, chipColumn, cat.chip);

            if (group.weightColumn >= 0) {
                clearCell(row, group.weightColumn);
                if (row.getCell(group.weightColumn) == null) {
                    row.createCell(group.weightColumn);
                }
            }
            if (group.otherWeightColumn >= 0) {
                if (cat.latestMedicalWeight != null
                        && !sheetPlan.weighDayDates.contains(cat.latestMedicalWeight.date)
                        && !cat.latestMedicalWeight.date.equals(runPlan.weighDay)) {
                    setText(row, group.otherWeightColumn, formatWeightRecord(cat.latestMedicalWeight));
                } else {
                    clearCell(row, group.otherWeightColumn);
                }
            }
            if (group.treatmentColumn >= 0) {
                clearCell(row, group.treatmentColumn);
                setText(row, group.treatmentColumn, cat.treatmentMarker);
            }
            for (TreatmentGroup historicalGroup : sheetPlan.groups) {
                if (historicalGroup == group) {
                    continue;
                }
                if (historicalGroup.weightColumn >= 0
                        && isBlankOrNa(readText(row.getCell(historicalGroup.weightColumn)))) {
                    WeightRecord historicalWeight = cat.weightOn(historicalGroup.date);
                    if (historicalWeight != null) {
                        setDecimal(workbook, row, historicalGroup.weightColumn,
                                historicalWeight.pounds);
                    } else {
                        setText(row, historicalGroup.weightColumn, "NA");
                    }
                }
                if (historicalGroup.treatmentColumn >= 0
                        && isBlankOrNa(readText(row.getCell(historicalGroup.treatmentColumn)))) {
                    setText(row, historicalGroup.treatmentColumn,
                            cat.treatmentMarkerOn(historicalGroup.date));
                }
            }
            if (cat.dose != null) {
                setDecimal(workbook, row, recommendedDoseColumn, cat.dose);
                incrementDoseCount(cat.usesAlternateProduct ? alternateDoseCounts : doseCounts,
                        cat.dose);
            } else if (cat.doseUnavailable) {
                doseUnavailableCount++;
            }
            if (notesColumn >= 0 && !cat.allergyBanner.isEmpty()) {
                appendNote(row, notesColumn, cat.allergyBanner);
            }
            lastRosterRow = Math.max(lastRosterRow, rowIndex);
        }

        for (int rowIndex = roster.getLastRowNum(); rowIndex > lastRosterRow; rowIndex--) {
            Row trailing = roster.getRow(rowIndex);
            if (trailing != null) {
                roster.removeRow(trailing);
            }
        }

        sortRosterRows(roster, FIRST_DATA_ROW, lastRosterRow, codeColumn,
                header.getLastCellNum(), formatter, cats);

        unmergeTopRows(roster, 2);
        roster.createFreezePane(2, FIRST_DATA_ROW);
        for (TreatmentGroup g : sheetPlan.groups) {
            if (g.weightColumn >= 0) {
                roster.setColumnWidth(g.weightColumn, 11 * 256);
            }
            if (g.treatmentColumn >= 0) {
                roster.setColumnWidth(g.treatmentColumn, 11 * 256);
            }
        }
        if (group.otherWeightColumn >= 0) {
            roster.setColumnWidth(group.otherWeightColumn, 20 * 256);
        }
        if (recommendedDoseColumn >= 0) {
            roster.setColumnWidth(recommendedDoseColumn, 13 * 256);
        }
        if (notesColumn >= 0) {
            roster.setColumnWidth(notesColumn, 30 * 256);
            disableWrapForColumn(workbook, roster, notesColumn, FIRST_DATA_ROW - 1, lastRosterRow);
        }
        roster.setAutoFilter(new CellRangeAddress(
                FIRST_DATA_ROW - 1,
                Math.max(FIRST_DATA_ROW - 1, lastRosterRow),
                0,
                header.getLastCellNum() - 1));
        return new SheetStats(doseCounts, alternateDoseCounts, doseUnavailableCount);
    }

    private static int compactRosterRows(
            Sheet roster,
            int firstDataRow,
            int lastRow,
            int codeColumn,
            DataFormatter formatter,
            Map<String, Integer> existingRows) {
        int writeRowIndex = firstDataRow;
        for (int rowIndex = firstDataRow; rowIndex <= lastRow; rowIndex++) {
            Row srcRow = roster.getRow(rowIndex);
            if (srcRow == null) {
                continue;
            }
            String code = formatter.formatCellValue(srcRow.getCell(codeColumn)).trim();
            if (code.isEmpty()) {
                continue;
            }
            if (rowIndex != writeRowIndex) {
                Row destRow = roster.getRow(writeRowIndex);
                if (destRow == null) {
                    destRow = roster.createRow(writeRowIndex);
                }
                destRow.setHeight(srcRow.getHeight());
                int cellCount = Math.max(srcRow.getLastCellNum(), destRow.getLastCellNum());
                for (int col = 0; col < cellCount; col++) {
                    Cell srcCell = srcRow.getCell(col);
                    Cell destCell = destRow.getCell(col);
                    if (srcCell == null) {
                        if (destCell != null) {
                            destCell.setBlank();
                        }
                    } else {
                        if (destCell == null) {
                            destCell = destRow.createCell(col);
                        }
                        copyShiftedCell(srcCell, destCell);
                    }
                }
                clearRowContents(srcRow);
                existingRows.put(code, writeRowIndex);
            }
            writeRowIndex++;
        }
        return writeRowIndex;
    }

    private static void sortRosterRows(
            Sheet roster,
            int firstDataRow,
            int lastRosterRow,
            int codeColumn,
            int headerColCount,
            DataFormatter formatter,
            List<CatRecord> sortedCats) {
        if (sortedCats.isEmpty() || lastRosterRow < firstDataRow) {
            return;
        }
        Map<String, RowSnapshot> snapshotsByCode = new LinkedHashMap<>();
        int maxCols = Math.max(0, headerColCount);
        for (int rowIndex = firstDataRow; rowIndex <= lastRosterRow; rowIndex++) {
            Row row = roster.getRow(rowIndex);
            if (row == null) {
                continue;
            }
            String code = formatter.formatCellValue(row.getCell(codeColumn)).trim();
            if (code.isEmpty()) {
                continue;
            }
            int colCount = Math.max(maxCols, row.getLastCellNum());
            snapshotsByCode.put(code, RowSnapshot.from(row, colCount));
        }

        for (int i = 0; i < sortedCats.size(); i++) {
            RowSnapshot snapshot = snapshotsByCode.get(sortedCats.get(i).code);
            if (snapshot == null) {
                continue;
            }
            int targetRowIndex = firstDataRow + i;
            Row targetRow = roster.getRow(targetRowIndex);
            if (targetRow == null) {
                targetRow = roster.createRow(targetRowIndex);
            }
            snapshot.writeTo(targetRow);
        }
    }

    private static final class RowSnapshot {
        private final short height;
        private final List<CellSnapshot> cells;

        private RowSnapshot(short height, List<CellSnapshot> cells) {
            this.height = height;
            this.cells = cells;
        }

        private static RowSnapshot from(Row row, int colCount) {
            List<CellSnapshot> cells = new ArrayList<>(colCount);
            for (int c = 0; c < colCount; c++) {
                cells.add(CellSnapshot.from(row.getCell(c)));
            }
            return new RowSnapshot(row.getHeight(), cells);
        }

        private void writeTo(Row targetRow) {
            targetRow.setHeight(height);
            int clearEnd = Math.max(cells.size(), targetRow.getLastCellNum());
            for (int c = 0; c < clearEnd; c++) {
                Cell cell = targetRow.getCell(c);
                if (c >= cells.size() || cells.get(c) == null) {
                    if (cell != null) {
                        targetRow.removeCell(cell);
                    }
                } else {
                    if (cell == null) {
                        cell = targetRow.createCell(c);
                    }
                    cells.get(c).writeTo(cell);
                }
            }
        }
    }

    private static final class CellSnapshot {
        private final CellType type;
        private final CellStyle style;
        private final String stringValue;
        private final double numericValue;
        private final boolean booleanValue;
        private final byte errorValue;

        private CellSnapshot(
                CellType type,
                CellStyle style,
                String stringValue,
                double numericValue,
                boolean booleanValue,
                byte errorValue) {
            this.type = type;
            this.style = style;
            this.stringValue = stringValue;
            this.numericValue = numericValue;
            this.booleanValue = booleanValue;
            this.errorValue = errorValue;
        }

        private static CellSnapshot from(Cell cell) {
            if (cell == null) {
                return null;
            }
            CellType type = cell.getCellType();
            CellStyle style = cell.getCellStyle();
            return switch (type) {
                case STRING -> new CellSnapshot(type, style, cell.getStringCellValue(), 0, false, (byte) 0);
                case NUMERIC -> new CellSnapshot(type, style, null, cell.getNumericCellValue(), false, (byte) 0);
                case BOOLEAN -> new CellSnapshot(type, style, null, 0, cell.getBooleanCellValue(), (byte) 0);
                case FORMULA -> new CellSnapshot(type, style, cell.getCellFormula(), 0, false, (byte) 0);
                case ERROR -> new CellSnapshot(type, style, null, 0, false, cell.getErrorCellValue());
                default -> new CellSnapshot(CellType.BLANK, style, null, 0, false, (byte) 0);
            };
        }

        private void writeTo(Cell dest) {
            dest.setCellStyle(style);
            switch (type) {
                case STRING -> dest.setCellValue(stringValue);
                case NUMERIC -> dest.setCellValue(numericValue);
                case BOOLEAN -> dest.setCellValue(booleanValue);
                case FORMULA -> dest.setCellFormula(stringValue);
                case ERROR -> dest.setCellErrorValue(errorValue);
                default -> dest.setBlank();
            }
        }
    }

    private static void clearRowContents(Row row) {
        for (Cell cell : row) {
            cell.setBlank();
        }
    }

    private static void clearCell(Row row, int column) {
        Cell cell = row.getCell(column);
        if (cell != null) {
            cell.setBlank();
        }
    }

    private static void copyRowStyles(Row template, Row target, int cellCount) {
        if (template == null) {
            return;
        }
        for (int column = 0; column < cellCount; column++) {
            Cell templateCell = template.getCell(column);
            if (templateCell != null) {
                Cell cell = target.createCell(column);
                cell.setCellStyle(templateCell.getCellStyle());
            }
        }
    }

    private static void updateSummaries(
            Workbook workbook,
            Sheet blueSheet,
            Sheet purpleSheet,
            List<CatRecord> blueCats,
            List<CatRecord> purpleCats,
            SheetStats blueStats,
            SheetStats purpleStats,
            RunPlan runPlan) {
        int totalCats = blueCats.size() + purpleCats.size();
        int blueRoomCount = 0;
        int greenRoomCount = 0;
        int qRoomCount = 0;
        for (CatRecord cat : blueCats) {
            if (!cat.location.isEmpty()) {
                char prefix = Character.toUpperCase(cat.location.charAt(0));
                if (prefix == 'B') {
                    blueRoomCount++;
                } else if (prefix == 'G') {
                    greenRoomCount++;
                } else if (prefix == 'Q') {
                    qRoomCount++;
                }
            }
        }

        Map<String, Integer> totalDoseCounts = new LinkedHashMap<>();
        for (Map.Entry<String, Integer> e : blueStats.doseCounts.entrySet()) {
            totalDoseCounts.merge(e.getKey(), e.getValue(), Integer::sum);
        }
        for (Map.Entry<String, Integer> e : purpleStats.doseCounts.entrySet()) {
            totalDoseCounts.merge(e.getKey(), e.getValue(), Integer::sum);
        }
        Map<String, Integer> totalAlternateDoseCounts = new LinkedHashMap<>();
        for (Map.Entry<String, Integer> e : blueStats.alternateDoseCounts.entrySet()) {
            totalAlternateDoseCounts.merge(e.getKey(), e.getValue(), Integer::sum);
        }
        for (Map.Entry<String, Integer> e : purpleStats.alternateDoseCounts.entrySet()) {
            totalAlternateDoseCounts.merge(e.getKey(), e.getValue(), Integer::sum);
        }
        int totalUnavailable = blueStats.doseUnavailableCount + purpleStats.doseUnavailableCount;

        String doseSentence = buildDoseSummarySentence(
                runPlan.product, totalDoseCounts, purpleStats.doseCounts,
                totalAlternateDoseCounts, purpleStats.alternateDoseCounts, totalUnavailable);
        String dateText = LocalDate.now().format(DISPLAY_DATE_FORMAT);

        writeDosageGuideRow(blueSheet);
        writeDosageGuideRow(purpleSheet);

        writeBlueGreenSummaryRow(workbook, blueSheet, totalCats, dateText,
                blueRoomCount, greenRoomCount, qRoomCount, doseSentence);
        writePurpleSummaryRow(workbook, purpleSheet, totalCats, dateText,
                purpleCats.size(), doseSentence);
        formatTopRowsLeftNoWrap(workbook, blueSheet, 2);
        formatTopRowsLeftNoWrap(workbook, purpleSheet, 2);
    }

    private static void writeDosageGuideRow(Sheet sheet) {
        Row row0 = sheet.getRow(0);
        if (row0 == null) {
            row0 = sheet.createRow(0);
        }
        Cell cell0 = row0.getCell(0);
        if (cell0 == null) {
            cell0 = row0.createCell(0);
        }
        cell0.setCellValue(DOSAGE_GUIDE_TEXT);
    }

    private static String buildDoseSummarySentence(
            FleaProduct product,
            Map<String, Integer> totalDoseCounts,
            Map<String, Integer> purpleDoseCounts,
            Map<String, Integer> totalAlternateDoseCounts,
            Map<String, Integer> purpleAlternateDoseCounts,
            int totalUnavailable) {
        StringBuilder sb = new StringBuilder();
        appendProductDoseCounts(sb, "Total", product, totalDoseCounts, purpleDoseCounts);
        boolean hasAlternateDoses = totalAlternateDoseCounts.values().stream().anyMatch(v -> v > 0);
        if (hasAlternateDoses) {
            sb.append(' ');
            appendProductDoseCounts(sb, "Alternate", product.alternating(),
                    totalAlternateDoseCounts, purpleAlternateDoseCounts);
        }
        if (totalUnavailable > 0) {
            sb.append(" Dose unavailable: ").append(totalUnavailable).append(".");
        }
        return sb.toString();
    }

    private static void appendProductDoseCounts(
            StringBuilder sb,
            String prefix,
            FleaProduct product,
            Map<String, Integer> totalDoseCounts,
            Map<String, Integer> purpleDoseCounts) {
        if (product == FleaProduct.ADVANTAGE) {
            int t023 = totalDoseCounts.getOrDefault("0.23", 0);
            int t04 = totalDoseCounts.getOrDefault("0.4", 0);
            int t08 = totalDoseCounts.getOrDefault("0.8", 0);
            int p023 = purpleDoseCounts.getOrDefault("0.23", 0);
            int p04 = purpleDoseCounts.getOrDefault("0.4", 0);
            int p08 = purpleDoseCounts.getOrDefault("0.8", 0);
            sb.append(prefix).append(" Advantage II doses needed: ")
                    .append(t023).append(" doses at 0.23mL, ")
                    .append(t04).append(" doses at 0.4mL, and ")
                    .append(t08).append(" doses at 0.8mL ")
                    .append("(Purple team needs ")
                    .append(p023).append(" of 0.23mL, ")
                    .append(p04).append(" of 0.4mL, ")
                    .append(p08).append(" of 0.8mL).");
        } else {
            int t025 = totalDoseCounts.getOrDefault("0.25", 0);
            int t05 = totalDoseCounts.getOrDefault("0.5", 0);
            int p025 = purpleDoseCounts.getOrDefault("0.25", 0);
            int p05 = purpleDoseCounts.getOrDefault("0.5", 0);
            sb.append(prefix).append(" Frontline doses needed: ")
                    .append(t025).append(" doses at 0.25mL and ")
                    .append(t05).append(" doses at 0.5mL ")
                    .append("(Purple team needs ")
                    .append(p025).append(" of 0.25mL, ")
                    .append(p05).append(" of 0.5mL).");
        }
    }

    private static void writeBlueGreenSummaryRow(
            Workbook workbook,
            Sheet sheet,
            int totalCats,
            String dateText,
            int blueCount,
            int greenCount,
            int qCount,
            String doseSentence) {
        Row row = sheet.getRow(1);
        if (row == null) {
            row = sheet.createRow(1);
        }
        Cell cell = row.getCell(0);
        if (cell == null) {
            cell = row.createCell(0);
        }

        String prefix = "There are " + totalCats + " cats and kittens in the shelter as of "
                + dateText + ": ";
        String bluePart = blueCount + " in blue";
        String comma = ", ";
        String greenPart = greenCount + " in green";
        String andPart = " and ";
        String qPart = qCount + " in quarantine";
        String suffix = ". " + doseSentence;

        XSSFRichTextString rich = new XSSFRichTextString(
                prefix + bluePart + comma + greenPart + andPart + qPart + suffix);
        Font baseFont = workbook.getFontAt(cell.getCellStyle().getFontIndex());
        Font blueFont = createColoredSummaryFont(workbook, baseFont, IndexedColors.BLUE);
        Font greenFont = createColoredSummaryFont(workbook, baseFont, IndexedColors.GREEN);
        Font redFont = createColoredSummaryFont(workbook, baseFont, IndexedColors.RED);

        int idx = prefix.length();
        rich.applyFont(0, idx, baseFont);
        rich.applyFont(idx, idx + bluePart.length(), blueFont);
        idx += bluePart.length();
        rich.applyFont(idx, idx + comma.length(), baseFont);
        idx += comma.length();
        rich.applyFont(idx, idx + greenPart.length(), greenFont);
        idx += greenPart.length();
        rich.applyFont(idx, idx + andPart.length(), baseFont);
        idx += andPart.length();
        rich.applyFont(idx, idx + qPart.length(), redFont);
        idx += qPart.length();
        rich.applyFont(idx, idx + suffix.length(), baseFont);

        cell.setCellValue(rich);
        applySummaryRowStyle(workbook, row, cell);
    }

    private static void writePurpleSummaryRow(
            Workbook workbook,
            Sheet sheet,
            int totalCats,
            String dateText,
            int purpleCount,
            String doseSentence) {
        Row row = sheet.getRow(1);
        if (row == null) {
            row = sheet.createRow(1);
        }
        Cell cell = row.getCell(0);
        if (cell == null) {
            cell = row.createCell(0);
        }

        String prefix = "There are " + totalCats + " cats and kittens in the shelter as of "
                + dateText + ": ";
        String purplePart = purpleCount + " in purple";
        String suffix = ". " + doseSentence;

        XSSFRichTextString rich = new XSSFRichTextString(prefix + purplePart + suffix);
        Font baseFont = workbook.getFontAt(cell.getCellStyle().getFontIndex());
        Font purpleFont = createColoredSummaryFont(workbook, baseFont, IndexedColors.VIOLET);

        int idx = prefix.length();
        rich.applyFont(0, idx, baseFont);
        rich.applyFont(idx, idx + purplePart.length(), purpleFont);
        idx += purplePart.length();
        rich.applyFont(idx, idx + suffix.length(), baseFont);

        cell.setCellValue(rich);
        applySummaryRowStyle(workbook, row, cell);
    }

    private static Font createColoredSummaryFont(
            Workbook workbook, Font baseFont, IndexedColors color) {
        Font font = workbook.createFont();
        font.setFontName(baseFont.getFontName());
        font.setFontHeightInPoints(baseFont.getFontHeightInPoints());
        font.setBold(true);
        font.setColor(color.getIndex());
        return font;
    }

    private static void applySummaryRowStyle(Workbook workbook, Row row, Cell cell) {
        CellStyle summaryStyle = workbook.createCellStyle();
        summaryStyle.cloneStyleFrom(cell.getCellStyle());
        summaryStyle.setWrapText(false);
        summaryStyle.setAlignment(HorizontalAlignment.LEFT);
        cell.setCellStyle(summaryStyle);
    }

    private static void formatTopRowsLeftNoWrap(Workbook workbook, Sheet sheet, int maxRowIndex) {
        if (sheet == null) {
            return;
        }
        Map<Short, CellStyle> styleCache = new LinkedHashMap<>();
        for (int r = 0; r <= maxRowIndex; r++) {
            Row row = sheet.getRow(r);
            if (row == null) {
                continue;
            }
            for (Cell cell : row) {
                short origIdx = cell.getCellStyle().getIndex();
                CellStyle updated = styleCache.get(origIdx);
                if (updated == null) {
                    updated = workbook.createCellStyle();
                    updated.cloneStyleFrom(cell.getCellStyle());
                    updated.setWrapText(false);
                    updated.setAlignment(HorizontalAlignment.LEFT);
                    styleCache.put(origIdx, updated);
                }
                cell.setCellStyle(updated);
            }
        }
    }

    private static void disableWrapForColumn(
            Workbook workbook, Sheet sheet, int column, int startRow, int endRow) {
        if (column < 0) {
            return;
        }
        Map<Short, CellStyle> styleCache = new LinkedHashMap<>();
        for (int r = startRow; r <= endRow; r++) {
            Row row = sheet.getRow(r);
            if (row == null) {
                continue;
            }
            Cell cell = row.getCell(column);
            if (cell == null) {
                continue;
            }
            short origIdx = cell.getCellStyle().getIndex();
            CellStyle updated = styleCache.get(origIdx);
            if (updated == null) {
                updated = workbook.createCellStyle();
                updated.cloneStyleFrom(cell.getCellStyle());
                updated.setWrapText(false);
                styleCache.put(origIdx, updated);
            }
            cell.setCellStyle(updated);
        }
    }

    private static final class SheetStats {
        private final Map<String, Integer> doseCounts;
        private final Map<String, Integer> alternateDoseCounts;
        private final int doseUnavailableCount;

        private SheetStats(
                Map<String, Integer> doseCounts,
                Map<String, Integer> alternateDoseCounts,
                int doseUnavailableCount) {
            this.doseCounts = doseCounts;
            this.alternateDoseCounts = alternateDoseCounts;
            this.doseUnavailableCount = doseUnavailableCount;
        }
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

    private static int findOptionalHeaderColumn(Row header, String expectedHeader) {
        for (Cell cell : header) {
            if (expectedHeader.equalsIgnoreCase(readText(cell))) {
                return cell.getColumnIndex();
            }
        }
        return -1;
    }

    private static void appendNote(Row row, int column, String note) {
        String existing = readText(row.getCell(column));
        if (existing.contains(note)) {
            return;
        }
        setText(row, column, existing.isEmpty() ? note : existing + " | " + note);
    }

    private static String formatWeightRecord(WeightRecord record) {
        return record == null ? ""
                : record.pounds.stripTrailingZeros().toPlainString() + " lb ("
                        + record.date.format(DISPLAY_DATE_FORMAT) + ")";
    }

    private static void incrementDoseCount(Map<String, Integer> counts, BigDecimal dose) {
        String key = dose.stripTrailingZeros().toPlainString();
        counts.put(key, counts.getOrDefault(key, 0) + 1);
    }

    private static Map<Character, Font> createLocationFonts(Workbook workbook) {
        Map<Character, Font> fonts = new LinkedHashMap<>();
        addLocationFont(workbook, fonts, 'B', IndexedColors.BLUE);
        addLocationFont(workbook, fonts, 'Q', IndexedColors.RED);
        addLocationFont(workbook, fonts, 'G', IndexedColors.GREEN);
        addLocationFont(workbook, fonts, 'P', IndexedColors.VIOLET);
        return fonts;
    }

    private static void addLocationFont(
            Workbook workbook, Map<Character, Font> fonts, char prefix, IndexedColors color) {
        Font font = workbook.createFont();
        font.setBold(true);
        font.setColor(color.getIndex());
        fonts.put(prefix, font);
    }

    private static void setLocationFont(
            Workbook workbook,
            Cell cell,
            String location,
            Map<Character, Font> fonts,
            Map<String, CellStyle> styleCache) {
        if (location == null || location.isEmpty()) {
            return;
        }
        char prefix = Character.toUpperCase(location.charAt(0));
        Font font = fonts.get(prefix);
        if (font == null) {
            return;
        }
        String cacheKey = prefix + ":" + cell.getCellStyle().getIndex();
        CellStyle style = styleCache.get(cacheKey);
        if (style == null) {
            style = workbook.createCellStyle();
            style.cloneStyleFrom(cell.getCellStyle());
            style.setFont(font);
            styleCache.put(cacheKey, style);
        }
        cell.setCellStyle(style);
    }

    private static int findChronologicalInsertColumn(
            List<TreatmentGroup> groups, LocalDate targetDate, int fallbackColumn) {
        List<TreatmentGroup> sorted = new ArrayList<>(groups);
        sorted.sort(Comparator.comparing(g -> g.date));
        for (TreatmentGroup g : sorted) {
            if (g.date.isAfter(targetDate) && g.weightColumn >= 0) {
                return Math.min(g.weightColumn, fallbackColumn);
            }
        }
        return fallbackColumn;
    }

    private static void shiftTreatmentGroupColumns(
            List<TreatmentGroup> groups, int startColumn, int shiftBy) {
        for (int i = 0; i < groups.size(); i++) {
            TreatmentGroup g = groups.get(i);
            int wCol = g.weightColumn >= startColumn ? g.weightColumn + shiftBy : g.weightColumn;
            int oCol = g.otherWeightColumn >= startColumn
                    ? g.otherWeightColumn + shiftBy
                    : g.otherWeightColumn;
            int tCol = g.treatmentColumn >= startColumn
                    ? g.treatmentColumn + shiftBy
                    : g.treatmentColumn;
            if (wCol != g.weightColumn || oCol != g.otherWeightColumn || tCol != g.treatmentColumn) {
                TreatmentGroup updated = new TreatmentGroup(g.date, wCol, oCol, tCol, g.product);
                groups.set(i, updated);
            }
        }
    }

    private static void hideOlderWeighDayGroups(Sheet sheet, List<TreatmentGroup> groups) {
        List<TreatmentGroup> sorted = new ArrayList<>(groups);
        sorted.sort(Comparator.comparing(g -> g.date));
        int visibleLimit = 4;
        int hideBeforeIndex = Math.max(0, sorted.size() - visibleLimit);
        for (int i = 0; i < sorted.size(); i++) {
            TreatmentGroup g = sorted.get(i);
            boolean hide = i < hideBeforeIndex;
            if (g.weightColumn >= 0) {
                sheet.setColumnHidden(g.weightColumn, hide);
            }
            if (g.treatmentColumn >= 0) {
                sheet.setColumnHidden(g.treatmentColumn, hide);
            }
        }
    }

    private static void updateWeightTrendingSheet(
            Workbook workbook,
            Sheet blueSheet,
            Sheet purpleSheet,
            List<CatRecord> blueCats,
            List<CatRecord> purpleCats,
            RunPlan runPlan) {
        Sheet trending = workbook.getSheet(REPORT_SHEET);
        if (trending == null) {
            return;
        }
        Row header = trending.getRow(TRENDING_HEADER_ROW);
        if (header == null) {
            return;
        }

        int locationCol = findHeaderColumn(header, "Location");
        int nameCol = findHeaderColumn(header, "Cat Name");
        int codeCol = findHeaderColumn(header, "Code");
        int chipCol = findHeaderColumn(header, "Chip #");
        int notesCol = findHeaderColumn(header, "Notes");

        int otherWeightCol = findOptionalHeaderColumn(header, OTHER_WEIGHT_HEADER);
        String currentWeightHeader = runPlan.weighDay.format(HEADER_DATE_FORMAT) + " Weight";
        int currentWeightCol = findOptionalHeaderColumn(header, currentWeightHeader);
        if (otherWeightCol >= 0 && (currentWeightCol < 0 || otherWeightCol != currentWeightCol - 1)) {
            shiftColumnsLeftFromRow(trending, TRENDING_HEADER_ROW, otherWeightCol, 1);
            notesCol -= 1;
            if (currentWeightCol > otherWeightCol) {
                currentWeightCol -= 1;
            }
            otherWeightCol = -1;
        }
        boolean insertedCurrentWeight = false;
        if (currentWeightCol < 0) {
            int insertAt = notesCol;
            shiftColumnsRightFromRow(trending, TRENDING_HEADER_ROW, insertAt, 2);
            notesCol += 2;
            CellStyle headerStyle = header.getCell(Math.max(0, insertAt - 1)).getCellStyle();
            createHeaderCell(header, insertAt, OTHER_WEIGHT_HEADER, headerStyle);
            createHeaderCell(header, insertAt + 1, currentWeightHeader, headerStyle);
            otherWeightCol = insertAt;
            currentWeightCol = insertAt + 1;
            insertedCurrentWeight = true;
        } else if (otherWeightCol < 0) {
            int insertAt = currentWeightCol;
            shiftColumnsRightFromRow(trending, TRENDING_HEADER_ROW, insertAt, 1);
            notesCol += 1;
            currentWeightCol += 1;
            CellStyle headerStyle = header.getCell(Math.max(0, insertAt - 1)).getCellStyle();
            createHeaderCell(header, insertAt, OTHER_WEIGHT_HEADER, headerStyle);
            otherWeightCol = insertAt;
        }
        trending.setColumnHidden(otherWeightCol, false);

        java.util.NavigableMap<LocalDate, FleaProduct> recordedHistory =
                WeighDayHistoryStore.loadHistory();
        for (Map.Entry<LocalDate, FleaProduct> entry : recordedHistory.entrySet()) {
            LocalDate histDate = entry.getKey();
            if (!histDate.isBefore(runPlan.weighDay)) {
                continue;
            }
            String histHeader = histDate.format(HEADER_DATE_FORMAT) + " Weight";
            if (findOptionalHeaderColumn(header, histHeader) >= 0) {
                continue;
            }
            int boundary = otherWeightCol >= 0 ? otherWeightCol : notesCol;
            int insertAt = boundary;
            for (int c = 0; c < header.getLastCellNum(); c++) {
                LocalDate colDate = parseWeightHeader(readText(header.getCell(c)));
                if (colDate != null && colDate.isAfter(histDate)) {
                    insertAt = Math.min(c, boundary);
                    break;
                }
            }
            shiftColumnsRightFromRow(trending, TRENDING_HEADER_ROW, insertAt, 1);
            notesCol += 1;
            if (otherWeightCol >= insertAt) {
                otherWeightCol += 1;
            }
            if (currentWeightCol >= insertAt) {
                currentWeightCol += 1;
            }
            CellStyle headerStyle = header.getCell(Math.max(0, insertAt - 1)).getCellStyle();
            createHeaderCell(header, insertAt, histHeader, headerStyle);
        }

        // Keep 3 historical weights + 1 current weight column visible (4 total)
        List<Integer> weightCols = new ArrayList<>();
        for (int c = 0; c < header.getLastCellNum(); c++) {
            if (parseWeightHeader(readText(header.getCell(c))) != null) {
                weightCols.add(c);
            }
        }
        if (insertedCurrentWeight) {
            int prevWeightCol = -1;
            for (int wCol : weightCols) {
                if (wCol < currentWeightCol) {
                    prevWeightCol = wCol;
                }
            }
            addWeightChangeYellowFormatting(trending, prevWeightCol, currentWeightCol);
        }
        int hideBefore = Math.max(0, weightCols.size() - 4);
        for (int i = 0; i < weightCols.size(); i++) {
            trending.setColumnHidden(weightCols.get(i), i < hideBefore);
        }

        // Unmerge rows 1-3 so columns A & B can be frozen cleanly
        unmergeTopRows(trending, 2);
        trending.createFreezePane(2, TRENDING_FIRST_DATA_ROW);

        Map<String, Integer> blueRowByCode = mapRowIndexByCode(blueSheet);
        Map<String, Integer> purpleRowByCode = mapRowIndexByCode(purpleSheet);
        Map<String, Integer> blueWeightCols = mapWeightColsByHeader(blueSheet);
        Map<String, Integer> purpleWeightCols = mapWeightColsByHeader(purpleSheet);
        int blueCodeCol = findHeaderColumn(blueSheet.getRow(FIRST_DATA_ROW - 1), "Code");
        int purpleCodeCol = findHeaderColumn(purpleSheet.getRow(FIRST_DATA_ROW - 1), "Code");
        int blueMaxRow = Math.max(blueSheet.getLastRowNum() + 100, 500);
        int purpleMaxRow = Math.max(purpleSheet.getLastRowNum() + 100, 500);
        int blueNotesCol = findOptionalHeaderColumn(blueSheet.getRow(FIRST_DATA_ROW - 1), "Notes");
        int purpleNotesCol = findOptionalHeaderColumn(purpleSheet.getRow(FIRST_DATA_ROW - 1), "Notes");
        int blueOtherWeightCol = findOptionalHeaderColumn(
                blueSheet.getRow(FIRST_DATA_ROW - 1), OTHER_WEIGHT_HEADER);
        int purpleOtherWeightCol = findOptionalHeaderColumn(
                purpleSheet.getRow(FIRST_DATA_ROW - 1), OTHER_WEIGHT_HEADER);

        // Clear existing data rows
        for (int r = TRENDING_FIRST_DATA_ROW; r <= trending.getLastRowNum(); r++) {
            Row existing = trending.getRow(r);
            if (existing != null) {
                clearRowContents(existing);
            }
        }

        List<CatRecord> allCats = new ArrayList<>(blueCats.size() + purpleCats.size());
        allCats.addAll(blueCats);
        allCats.addAll(purpleCats);

        Map<Character, Font> locationFonts = createLocationFonts(workbook);
        Map<String, CellStyle> locationStyles = new LinkedHashMap<>();
        int rowIndex = TRENDING_FIRST_DATA_ROW;
        for (CatRecord cat : allCats) {
            Row row = trending.getRow(rowIndex);
            if (row == null) {
                row = trending.createRow(rowIndex);
                copyRowStyles(trending.getRow(TRENDING_FIRST_DATA_ROW), row, header.getLastCellNum());
            }
            setText(row, locationCol, cat.location);
            setLocationFont(workbook, row.getCell(locationCol), cat.location,
                    locationFonts, locationStyles);
            setText(row, nameCol, cat.name);
            setText(row, codeCol, cat.code);
            setText(row, chipCol, cat.chip);

            boolean isPurple = purpleRowByCode.containsKey(cat.code);
            String sourceSheetName = isPurple ? PURPLE_ROSTER_SHEET : BLUE_ROSTER_SHEET;
            Sheet sourceSheet = isPurple ? purpleSheet : blueSheet;
            Integer sourceRowIdx = isPurple
                    ? purpleRowByCode.get(cat.code)
                    : blueRowByCode.get(cat.code);
            Map<String, Integer> sourceWeightCols = isPurple ? purpleWeightCols : blueWeightCols;
            int sourceNotesCol = isPurple ? purpleNotesCol : blueNotesCol;
            int sourceOtherWeightCol = isPurple ? purpleOtherWeightCol : blueOtherWeightCol;
            String sourceCodeColLetter = CellReference.convertNumToColString(
                    isPurple ? purpleCodeCol : blueCodeCol);
            int sourceStartExcelRow = FIRST_DATA_ROW + 1;
            int sourceEndExcelRow = isPurple ? purpleMaxRow : blueMaxRow;
            int trendingExcelRow = rowIndex + 1;
            String trendingCodeRef = "$" + CellReference.convertNumToColString(codeCol) + trendingExcelRow;
            String matchRange = "'" + sourceSheetName + "'!$" + sourceCodeColLetter + "$"
                    + sourceStartExcelRow + ":$" + sourceCodeColLetter + "$" + sourceEndExcelRow;

            if (sourceRowIdx != null) {
                for (int wCol : weightCols) {
                    String wHeader = readText(header.getCell(wCol));
                    Integer srcCol = sourceWeightCols.get(wHeader);
                    boolean isCurrentWeight = wCol == currentWeightCol;
                    if (srcCol != null) {
                        String colLetter = CellReference.convertNumToColString(srcCol);
                        String valueRange = "'" + sourceSheetName + "'!" + colLetter + "$"
                                + sourceStartExcelRow + ":" + colLetter + "$" + sourceEndExcelRow;
                        String lookup = "INDEX(" + valueRange + ",MATCH(" + trendingCodeRef + ","
                                + matchRange + ",0))";
                        Cell cell = row.getCell(wCol);
                        if (cell == null) {
                            cell = row.createCell(wCol);
                        }
                        if (isCurrentWeight) {
                            cell.setCellFormula(
                                    "IFERROR(IF(" + lookup + "=\"\",\"\"," + lookup + "),\"\")");
                        } else {
                            cell.setCellFormula(
                                    "IFERROR(IF(OR(" + lookup + "=\"\"," + lookup
                                            + "=\"x\"),\"NA\"," + lookup + "),\"NA\")");
                        }
                    } else if (!isCurrentWeight) {
                        setText(row, wCol, "NA");
                    }
                }
                if (otherWeightCol >= 0) {
                    if (sourceOtherWeightCol >= 0) {
                        String colLetter = CellReference.convertNumToColString(sourceOtherWeightCol);
                        String valueRange = "'" + sourceSheetName + "'!" + colLetter + "$"
                                + sourceStartExcelRow + ":" + colLetter + "$" + sourceEndExcelRow;
                        String lookup = "INDEX(" + valueRange + ",MATCH(" + trendingCodeRef + ","
                                + matchRange + ",0))";
                        Cell cell = row.getCell(otherWeightCol);
                        if (cell == null) {
                            cell = row.createCell(otherWeightCol);
                        }
                        cell.setCellFormula(
                                "IFERROR(IF(" + lookup + "=\"\",\"NA\"," + lookup + "),\"NA\")");
                    } else {
                        setText(row, otherWeightCol, "NA");
                    }
                }
                if (sourceNotesCol >= 0) {
                    Row srcRow = sourceSheet.getRow(sourceRowIdx);
                    String noteText = srcRow == null ? "" : readText(srcRow.getCell(sourceNotesCol));
                    if (!noteText.isEmpty()) {
                        setText(row, notesCol, noteText);
                    }
                }
            }
            rowIndex++;
        }

        int lastRow = Math.max(TRENDING_HEADER_ROW, rowIndex - 1);
        for (int wCol : weightCols) {
            trending.setColumnWidth(wCol, 11 * 256);
        }
        if (otherWeightCol >= 0) {
            trending.setColumnWidth(otherWeightCol, 20 * 256);
        }
        if (notesCol >= 0) {
            trending.setColumnWidth(notesCol, 30 * 256);
            disableWrapForColumn(workbook, trending, notesCol, TRENDING_HEADER_ROW, lastRow);
        }
        formatTopRowsLeftNoWrap(workbook, trending, 0);
        trending.setAutoFilter(new CellRangeAddress(
                TRENDING_HEADER_ROW, lastRow, 0, notesCol));
    }

    private static void shiftColumnsLeftFromRow(
            Sheet sheet, int startRow, int startColumn, int shiftBy) {
        if (shiftBy <= 0) {
            return;
        }
        Row header = sheet.getRow(startRow);
        int lastCol = header == null ? 0 : Math.max(0, header.getLastCellNum() - 1);
        for (int r = startRow; r <= sheet.getLastRowNum(); r++) {
            Row row = sheet.getRow(r);
            if (row == null) {
                continue;
            }
            int rowLast = Math.max(lastCol, row.getLastCellNum() - 1);
            for (int c = startColumn; c <= rowLast - shiftBy; c++) {
                Cell src = row.getCell(c + shiftBy);
                Cell dest = row.getCell(c);
                if (src == null) {
                    if (dest != null) {
                        row.removeCell(dest);
                    }
                } else {
                    if (dest == null) {
                        dest = row.createCell(c);
                    }
                    copyShiftedCell(src, dest);
                }
            }
            for (int c = Math.max(startColumn, rowLast - shiftBy + 1); c <= rowLast; c++) {
                Cell cleared = row.getCell(c);
                if (cleared != null) {
                    row.removeCell(cleared);
                }
            }
        }
        for (int c = startColumn; c <= lastCol - shiftBy; c++) {
            sheet.setColumnWidth(c, sheet.getColumnWidth(c + shiftBy));
        }
    }

    private static void shiftColumnsRightFromRow(
            Sheet sheet, int startRow, int startColumn, int shiftBy) {
        if (shiftBy <= 0) {
            return;
        }
        Row header = sheet.getRow(startRow);
        int lastCol = header == null ? 0 : Math.max(0, header.getLastCellNum() - 1);
        for (int r = startRow; r <= sheet.getLastRowNum(); r++) {
            Row row = sheet.getRow(r);
            if (row == null) {
                continue;
            }
            int rowLast = Math.max(lastCol, row.getLastCellNum() - 1);
            for (int c = rowLast; c >= startColumn; c--) {
                Cell src = row.getCell(c);
                Cell dest = row.getCell(c + shiftBy);
                if (src == null) {
                    if (dest != null) {
                        row.removeCell(dest);
                    }
                } else {
                    if (dest == null) {
                        dest = row.createCell(c + shiftBy);
                    }
                    copyShiftedCell(src, dest);
                }
            }
            for (int c = startColumn; c < startColumn + shiftBy; c++) {
                Cell cleared = row.getCell(c);
                if (cleared != null) {
                    row.removeCell(cleared);
                }
            }
        }
        for (int c = lastCol; c >= startColumn; c--) {
            sheet.setColumnWidth(c + shiftBy, sheet.getColumnWidth(c));
        }
    }

    private static void addWeightChangeYellowFormatting(Sheet sheet, int prevCol, int currCol) {
        if (prevCol < 0 || currCol <= prevCol) {
            return;
        }
        String prevLetter = CellReference.convertNumToColString(prevCol);
        String currLetter = CellReference.convertNumToColString(currCol);
        String prevVal = "IFERROR(VALUE(TRIM(SUBSTITUTE(SUBSTITUTE(LOWER(" + prevLetter + "3),\"lbs\",\"\"),\"lb\",\"\"))),0)";
        String currVal = "IFERROR(VALUE(TRIM(SUBSTITUTE(SUBSTITUTE(LOWER(" + currLetter + "3),\"lbs\",\"\"),\"lb\",\"\"))),0)";
        String formula = "AND(" + prevVal + ">0," + currVal + ">0,ABS(" + currVal + "-" + prevVal + ")/"
                + prevVal + ">=0.05)";
        SheetConditionalFormatting scf = sheet.getSheetConditionalFormatting();
        ConditionalFormattingRule rule = scf.createConditionalFormattingRule(formula);
        PatternFormatting fill = rule.createPatternFormatting();
        fill.setFillBackgroundColor(IndexedColors.YELLOW.getIndex());
        fill.setFillPattern(PatternFormatting.SOLID_FOREGROUND);
        CellRangeAddress[] ranges = { new CellRangeAddress(TRENDING_FIRST_DATA_ROW, 1000, currCol, currCol) };
        scf.addConditionalFormatting(ranges, rule);
    }

    private static Map<String, Integer> mapRowIndexByCode(Sheet sheet) {
        Map<String, Integer> map = new LinkedHashMap<>();
        Row header = sheet.getRow(FIRST_DATA_ROW - 1);
        if (header == null) {
            return map;
        }
        int codeCol = findHeaderColumn(header, "Code");
        DataFormatter fmt = new DataFormatter();
        for (int r = FIRST_DATA_ROW; r <= sheet.getLastRowNum(); r++) {
            Row row = sheet.getRow(r);
            if (row == null) {
                continue;
            }
            String code = fmt.formatCellValue(row.getCell(codeCol)).trim();
            if (!code.isEmpty()) {
                map.put(code, r);
            }
        }
        return map;
    }

    private static Map<String, Integer> mapWeightColsByHeader(Sheet sheet) {
        Map<String, Integer> map = new LinkedHashMap<>();
        Row header = sheet.getRow(FIRST_DATA_ROW - 1);
        if (header == null) {
            return map;
        }
        for (int c = 0; c < header.getLastCellNum(); c++) {
            String text = readText(header.getCell(c));
            if (parseWeightHeader(text) != null) {
                map.put(text, c);
            }
        }
        return map;
    }

    private static void shiftColumnsRight(Sheet sheet, int startColumn, int shiftBy) {
        if (shiftBy <= 0) {
            return;
        }
        Row header = sheet.getRow(FIRST_DATA_ROW - 1);
        int lastCol = header == null ? 0 : Math.max(0, header.getLastCellNum() - 1);
        for (int r = FIRST_DATA_ROW - 1; r <= sheet.getLastRowNum(); r++) {
            Row row = sheet.getRow(r);
            if (row == null) {
                continue;
            }
            int rowLast = Math.max(lastCol, row.getLastCellNum() - 1);
            for (int c = rowLast; c >= startColumn; c--) {
                Cell src = row.getCell(c);
                Cell dest = row.getCell(c + shiftBy);
                if (src == null) {
                    if (dest != null) {
                        row.removeCell(dest);
                    }
                } else {
                    if (dest == null) {
                        dest = row.createCell(c + shiftBy);
                    }
                    copyShiftedCell(src, dest);
                }
            }
            for (int c = startColumn; c < startColumn + shiftBy; c++) {
                Cell cleared = row.getCell(c);
                if (cleared != null) {
                    row.removeCell(cleared);
                }
            }
        }
        for (int c = lastCol; c >= startColumn; c--) {
            sheet.setColumnWidth(c + shiftBy, sheet.getColumnWidth(c));
        }
    }

    private static void copyShiftedCell(Cell src, Cell dest) {
        dest.setCellStyle(src.getCellStyle());
        switch (src.getCellType()) {
            case STRING -> dest.setCellValue(src.getStringCellValue());
            case NUMERIC -> dest.setCellValue(src.getNumericCellValue());
            case BOOLEAN -> dest.setCellValue(src.getBooleanCellValue());
            case FORMULA -> dest.setCellFormula(src.getCellFormula());
            case ERROR -> dest.setCellErrorValue(src.getErrorCellValue());
            default -> dest.setBlank();
        }
    }

    private static TreatmentGroup insertTreatmentGroup(
            Sheet sheet,
            Row header,
            int startColumn,
            LocalDate weighDay,
            FleaProduct product) {
        CellStyle headerStyle = header.getCell(Math.max(0, startColumn - 1)).getCellStyle();
        String datePrefix = weighDay.format(HEADER_DATE_FORMAT);
        createHeaderCell(header, startColumn, datePrefix + " Weight", headerStyle);
        createHeaderCell(header, startColumn + 1, datePrefix + " " + product.label, headerStyle);
        addTreatmentGroupValidations(sheet, startColumn, startColumn + 1);
        return new TreatmentGroup(weighDay, startColumn, -1, startColumn + 1, product);
    }

    private static void addTreatmentGroupValidations(Sheet sheet, int weightCol, int treatmentCol) {
        DataValidationHelper helper = sheet.getDataValidationHelper();
        String colLetter = CellReference.convertNumToColString(treatmentCol);
        String formula = "=OR(ISNUMBER(" + colLetter + "5),"
                + "LEFT(LOWER(" + colLetter + "5),4)=\"skip\","
                + "LEFT(LOWER(" + colLetter + "5),2)=\"no\","
                + "LEFT(LOWER(" + colLetter + "5),4)=\"give\")";
        DataValidationConstraint treatConstraint = helper.createCustomConstraint(formula);
        DataValidation treatDv = helper.createValidation(
                treatConstraint, new CellRangeAddressList(FIRST_DATA_ROW, 1000, treatmentCol, treatmentCol));
        treatDv.setShowErrorBox(true);
        treatDv.createErrorBox("Invalid Entry",
                "Enter a dosage number (e.g., 0.4), or a Skip / No / Give note.");
        sheet.addValidationData(treatDv);
    }

    private static int insertOtherWeightColumn(Row header, int column) {
        CellStyle style = header.getCell(Math.max(0, column - 1)).getCellStyle();
        createHeaderCell(header, column, OTHER_WEIGHT_HEADER, style);
        return column;
    }

    private static void createHeaderCell(Row header, int column, String value, CellStyle style) {
        Cell cell = header.createCell(column);
        cell.setCellValue(value);
        cell.setCellStyle(style);
    }

    private static void unmergeTopRows(Sheet sheet, int maxRowIndex) {
        for (int index = sheet.getNumMergedRegions() - 1; index >= 0; index--) {
            CellRangeAddress merged = sheet.getMergedRegion(index);
            if (merged.getFirstRow() <= maxRowIndex) {
                sheet.removeMergedRegion(index);
            }
        }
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
        syncShelterRoster(Path.of(DEFAULT_WORKBOOK));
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

    private static void setDecimal(Workbook workbook, Row row, int column, BigDecimal value) {
        if (value != null) {
            Cell cell = row.getCell(column);
            if (cell == null) {
                cell = row.createCell(column);
            }
            cell.setCellValue(value.doubleValue());
            CellStyle style = workbook.createCellStyle();
            style.cloneStyleFrom(cell.getCellStyle());
            style.setDataFormat(workbook.createDataFormat().getFormat("0.##"));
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

    private static boolean isBlankOrNa(String value) {
        return value.isEmpty() || "NA".equalsIgnoreCase(value);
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
        FRONTLINE("Frontline", "Frontline"),
        ADVANTAGE("Adv II", "Advantage II"),
        BRAVECTO("Bravecto", "Bravecto");

        private final String label;
        private final String summaryLabel;

        FleaProduct(String label, String summaryLabel) {
            this.label = label;
            this.summaryLabel = summaryLabel;
        }

        public String getLabel() {
            return label;
        }

        public String getSummaryLabel() {
            return summaryLabel;
        }

        public FleaProduct alternating() {
            return this == ADVANTAGE ? FRONTLINE : ADVANTAGE;
        }
    }

    private static final class RunPlan {
        private final LocalDate weighDay;
        private final FleaProduct product;
        private final SheetPlan blue;
        private final SheetPlan purple;

        private RunPlan(
                LocalDate weighDay,
                FleaProduct product,
                SheetPlan blue,
                SheetPlan purple) {
            this.weighDay = weighDay;
            this.product = product;
            this.blue = blue;
            this.purple = purple;
        }

        private WeightRecord previousWeightFor(String code) {
            WeightRecord blueWeight = blue.previousWeights.get(code);
            if (blueWeight != null) {
                return blueWeight;
            }
            return purple.previousWeights.get(code);
        }

        private SheetPlan sheetPlan(String sheetName) {
            if (BLUE_ROSTER_SHEET.equals(sheetName)) {
                return blue;
            }
            if (PURPLE_ROSTER_SHEET.equals(sheetName)) {
                return purple;
            }
            throw new IllegalArgumentException("Unknown roster sheet: " + sheetName);
        }

        private boolean isAlreadyBuilt() {
            return blue.runGroupAlreadyExisted && purple.runGroupAlreadyExisted;
        }
    }

    private static final class SheetPlan {
        private final String sheetName;
        private final LocalDate latestWeighDay;
        private final TreatmentGroup latestGroup;
        private TreatmentGroup runGroup;
        private int otherWeightColumn;
        private final Map<String, WeightRecord> previousWeights;
        private final List<TreatmentGroup> groups;
        private final Set<LocalDate> weighDayDates;
        private boolean runGroupAlreadyExisted;

        private SheetPlan(
                String sheetName,
                LocalDate latestWeighDay,
                TreatmentGroup latestGroup,
                TreatmentGroup runGroup,
                int otherWeightColumn,
                Map<String, WeightRecord> previousWeights,
                List<TreatmentGroup> groups,
                Set<LocalDate> weighDayDates) {
            this.sheetName = sheetName;
            this.latestWeighDay = latestWeighDay;
            this.latestGroup = latestGroup;
            this.runGroup = runGroup;
            this.otherWeightColumn = otherWeightColumn;
            this.previousWeights = previousWeights;
            this.groups = groups;
            this.weighDayDates = weighDayDates;
        }
    }

    private static final class TreatmentGroup {
        private final LocalDate date;
        private final int weightColumn;
        private int otherWeightColumn;
        private final int treatmentColumn;
        private final FleaProduct product;

        private TreatmentGroup(
                LocalDate date,
                int weightColumn,
                int otherWeightColumn,
                int treatmentColumn,
                FleaProduct product) {
            this.date = date;
            this.weightColumn = weightColumn;
            this.otherWeightColumn = otherWeightColumn;
            this.treatmentColumn = treatmentColumn;
            this.product = product;
        }

        private boolean isComplete() {
            return treatmentColumn >= 0 && product != null;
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
        private final String dose;

        public FleaTreatmentRecord(FleaProduct product, LocalDate date) {
            this(product, date, "");
        }

        public FleaTreatmentRecord(FleaProduct product, LocalDate date, String dose) {
            if (product == null || date == null) {
                throw new IllegalArgumentException("A flea product and its treatment date are required.");
            }
            this.product = product;
            this.date = date;
            this.dose = dose == null ? "" : dose.trim();
        }
    }

    public static final class CatRecord {
        private final String location;
        private final String name;
        private final String code;
        private final String chip;
        private LocalDate checkInDate;
        private final List<WeightRecord> medicalWeights = new ArrayList<>();
        private final List<FleaTreatmentRecord> fleaTreatments = new ArrayList<>();
        private WeightRecord latestMedicalWeight;
        private FleaTreatmentRecord latestFleaTreatment;

        private WeightRecord weightOn(LocalDate date) {
            WeightRecord match = null;
            for (WeightRecord record : medicalWeights) {
                if (record.date.equals(date)) {
                    match = record;
                }
            }
            return match;
        }

        private String treatmentMarkerOn(LocalDate date) {
            FleaTreatmentRecord match = null;
            for (FleaTreatmentRecord record : fleaTreatments) {
                if (record.date.equals(date)) {
                    match = record;
                }
            }
            if (match == null) {
                return "NA";
            }
            return match.dose.isEmpty() ? "x" : match.dose;
        }
        private String allergyBanner = "";
        private String treatmentMarker = "";
        private BigDecimal dose;
        private boolean usesAlternateProduct;
        private boolean doseUnavailable;

        private CatRecord(String location, String name, String code, String chip) {
            if (name == null || name.trim().isEmpty() || code == null || code.trim().isEmpty()) {
                throw new IllegalArgumentException("Each cat needs a name and a shelter code.");
            }
            this.location = location == null ? "" : location;
            this.name = name;
            this.code = code;
            this.chip = chip == null ? "" : chip;
        }
    }

    private static void applyMovedCells(
            Workbook workbook,
            Row targetHeader,
            Row targetRow,
            List<MovedCell> movedCells) {
        int headerCols = targetHeader.getLastCellNum();
        Map<String, List<Integer>> columnsByHeader = new LinkedHashMap<>();
        for (int col = 0; col < headerCols; col++) {
            String headerName = readText(targetHeader.getCell(col));
            if (!headerName.isEmpty()) {
                columnsByHeader.computeIfAbsent(headerName, k -> new ArrayList<>()).add(col);
            }
        }

        for (MovedCell moved : movedCells) {
            int targetCol = -1;
            if (moved.columnIndex >= 0 && moved.columnIndex < headerCols
                    && moved.headerName.equals(readText(targetHeader.getCell(moved.columnIndex)))) {
                targetCol = moved.columnIndex;
            } else {
                List<Integer> matches = columnsByHeader.get(moved.headerName);
                if (matches != null && moved.occurrenceIndex < matches.size()) {
                    targetCol = matches.get(moved.occurrenceIndex);
                }
            }
            if (targetCol < 0) {
                continue;
            }
            Cell target = targetRow.getCell(targetCol);
            if (target == null) {
                target = targetRow.createCell(targetCol);
            }
            moved.writeTo(workbook, target);
        }
    }

    private static final class MovedCell {
        private final int columnIndex;
        private final String headerName;
        private final int occurrenceIndex;
        private final CellType cellType;
        private final String stringValue;
        private final double numericValue;
        private final boolean booleanValue;
        private final boolean isDate;
        private final String dataFormat;

        private MovedCell(
                int columnIndex,
                String headerName,
                int occurrenceIndex,
                CellType cellType,
                String stringValue,
                double numericValue,
                boolean booleanValue,
                boolean isDate,
                String dataFormat) {
            this.columnIndex = columnIndex;
            this.headerName = headerName;
            this.occurrenceIndex = occurrenceIndex;
            this.cellType = cellType;
            this.stringValue = stringValue;
            this.numericValue = numericValue;
            this.booleanValue = booleanValue;
            this.isDate = isDate;
            this.dataFormat = dataFormat;
        }

        private static MovedCell from(
                int columnIndex, String headerName, int occurrenceIndex, Cell cell) {
            CellType type = cell.getCellType() == CellType.FORMULA
                    ? cell.getCachedFormulaResultType()
                    : cell.getCellType();
            String dataFormat = cell.getCellStyle() != null
                    ? cell.getCellStyle().getDataFormatString()
                    : null;
            return switch (type) {
                case NUMERIC -> new MovedCell(
                        columnIndex,
                        headerName,
                        occurrenceIndex,
                        CellType.NUMERIC,
                        null,
                        cell.getNumericCellValue(),
                        false,
                        DateUtil.isCellDateFormatted(cell),
                        dataFormat);
                case BOOLEAN -> new MovedCell(
                        columnIndex,
                        headerName,
                        occurrenceIndex,
                        CellType.BOOLEAN,
                        null,
                        0,
                        cell.getBooleanCellValue(),
                        false,
                        dataFormat);
                default -> new MovedCell(
                        columnIndex,
                        headerName,
                        occurrenceIndex,
                        CellType.STRING,
                        cell.toString(),
                        0,
                        false,
                        false,
                        dataFormat);
            };
        }

        private void writeTo(Workbook workbook, Cell target) {
            switch (cellType) {
                case NUMERIC -> {
                    target.setCellValue(numericValue);
                    if (isDate || (dataFormat != null && !dataFormat.isEmpty())) {
                        CellStyle style = workbook.createCellStyle();
                        style.cloneStyleFrom(target.getCellStyle());
                        if (dataFormat != null && !dataFormat.isEmpty()) {
                            style.setDataFormat(workbook.createDataFormat().getFormat(dataFormat));
                        }
                        target.setCellStyle(style);
                    }
                }
                case BOOLEAN -> target.setCellValue(booleanValue);
                default -> target.setCellValue(stringValue == null ? "" : stringValue);
            }
        }
    }
}
