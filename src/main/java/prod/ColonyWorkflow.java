package prod;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Name;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.TimeoutException;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.WebDriverWait;

import java.text.Normalizer;
import java.time.Duration;
import java.util.ArrayList;
import java.util.Comparator;
import java.util.HashSet;
import java.util.List;
import java.util.Locale;
import java.util.Set;

import static helpers.WorkflowSupport.getCell;
import static helpers.WorkflowSupport.getCellValueAsString;
import static helpers.WorkflowSupport.getColumnIndexByHeader;
import static helpers.WorkflowSupport.waitForFormSubmission;

public final class ColonyWorkflow {
    private static final String SHEET_NAME = "Add Colony";
    private static final String RELEASE_VALIDATION_SHEET = "Release Validation";
    private static final String RELEASE_AREA_RANGE = "ReleaseAreas";
    private static final By CONTINUE_BUTTON = By.cssSelector(
            "div[id='content'] input[id='submit'][name='submit'][type='submit'][value='Continue']");
    private static final double MIN_NAME_SIMILARITY = 0.82;
    private static final double MIN_DESCRIPTION_SIMILARITY = 0.62;
    private static final double MIN_ADDRESS_SIMILARITY = 0.90;
    private static final double MIN_NAME_SIMILARITY_WITH_ADDRESS = 0.65;
    private static final double AMBIGUOUS_SCORE_GAP = 0.06;
    private static final By ADD_BUTTON = By.cssSelector(
            "input[type='submit'][id='submit'][name='submit'][value='Add']");

    private ColonyWorkflow() {
    }

    public static Sheet findAddColonySheet(Workbook workbook) {
        return workbook.getSheet(SHEET_NAME);
    }

    public static Sheet requireAddColonySheet(Workbook workbook) {
        Sheet sheet = workbook.getSheet(SHEET_NAME);
        if (sheet == null) {
            throw new IllegalStateException(
                    "The workbook is missing its " + SHEET_NAME + " sheet.");
        }
        validateAddColonyHeaders(sheet);
        return sheet;
    }

    private static void validateAddColonyHeaders(Sheet sheet) {
        getColumnIndexByHeader(sheet, "Release Area");
        getColumnIndexByHeader(sheet, "Address, Business and/or Caretaker Name");
        getColumnIndexByHeader(sheet, "Workflow Notes");
        getColumnIndexByHeader(sheet, "Verified New Colony");
    }

    public static boolean hasData(Sheet sheet, int rowIndex) {
        int areaColumn = findColumnIndexByHeader(sheet, "Release Area");
        return areaColumn >= 0 && !getCellValueAsString(getCell(sheet, rowIndex, areaColumn)).trim().isEmpty();
    }

    public static boolean hasWorkflowNote(Sheet sheet, int rowIndex) {
        int notesColumn = findColumnIndexByHeader(sheet, "Workflow Notes");
        return notesColumn >= 0 && !getCellValueAsString(getCell(sheet, rowIndex, notesColumn)).trim().isEmpty();
    }

    public static void addColony(
            WebDriver driver,
            Sheet sheet,
            int rowIndex,
            Workbook workbook,
            Sheet releaseInfoSheet) {
        addColony(driver, sheet, rowIndex, workbook, releaseInfoSheet, true);
    }

    public static void addColony(
            WebDriver driver,
            Sheet sheet,
            int rowIndex,
            Workbook workbook,
            Sheet releaseInfoSheet,
            boolean updateReleaseAreaValidation) {
        int spreadsheetRow = rowIndex + 1;
        String requestedName = value(sheet, rowIndex, "Release Area").trim();
        String description = value(
                sheet, rowIndex, "Address, Business and/or Caretaker Name").trim();
        String verifiedNewColony = value(sheet, rowIndex, "Verified New Colony").trim();
        if (requestedName.isEmpty()) {
            throw new IllegalArgumentException(
                    "Add Colony row " + spreadsheetRow + " requires a Release Area name.");
        }
        if (!verifiedNewColony.isEmpty()
                && !"Yes".equalsIgnoreCase(verifiedNewColony)
                && !"No".equalsIgnoreCase(verifiedNewColony)) {
            throw new IllegalArgumentException(
                    "Add Colony row " + spreadsheetRow
                            + " Verified New Colony must be Yes, No, or blank.");
        }
        setValue(sheet, rowIndex, "Workflow Notes", "");

        if (!"Yes".equalsIgnoreCase(verifiedNewColony)) {
            navigateToShelterHome(driver);
            new WebDriverWait(driver, Duration.ofSeconds(15))
                    .until(ExpectedConditions.elementToBeClickable(
                            By.cssSelector("a[href='releaseBrowse.php']")))
                    .click();
            new WebDriverWait(driver, Duration.ofSeconds(15))
                    .until(ExpectedConditions.presenceOfElementLocated(
                            By.cssSelector("table.sortable")));

            List<ReleaseArea> releaseAreas = readReleaseAreas(driver);
            List<AreaMatch> matches = findMatches(requestedName, description, releaseAreas);
            if (matches.size() > 1
                    && matches.get(0).score - matches.get(1).score < AMBIGUOUS_SCORE_GAP) {
                setValue(
                        sheet,
                        rowIndex,
                        "Workflow Notes",
                        "Manual review required; possible existing areas: "
                                + matches.get(0).area.name + " / " + matches.get(1).area.name + ".");
                return;
            }
            if (!matches.isEmpty()) {
                ReleaseArea existingArea = matches.get(0).area;
                if (updateReleaseAreaValidation) {
                    ensureReleaseAreaInValidation(workbook, existingArea.name);
                }
                replaceReleaseAreaReference(
                        releaseInfoSheet, requestedName, existingArea.name);
                setValue(
                        sheet,
                        rowIndex,
                        "Workflow Notes",
                        "Used existing Release Area instead of adding a new one: "
                                + existingArea.name + ".");
                return;
            }
        }

        navigateToShelterHome(driver);
        new WebDriverWait(driver, Duration.ofSeconds(15))
                .until(ExpectedConditions.elementToBeClickable(
                        By.cssSelector("a[href='/rap/add.php']")))
                .click();
        WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(15));
        wait.until(ExpectedConditions.visibilityOfElementLocated(By.name("n")));
        driver.findElement(By.name("n")).sendKeys(requestedName);
        driver.findElement(By.name("desc")).sendKeys(description);

        List<WebElement> addButtons = driver.findElements(ADD_BUTTON);
        if (addButtons.size() != 1 || !addButtons.get(0).isDisplayed()) {
            throw new IllegalStateException(
                    "Add Colony row " + spreadsheetRow
                            + " expected exactly one visible Add Release Area button, but found "
                            + addButtons.size() + ".");
        }
        String formUrl = driver.getCurrentUrl();
        addButtons.get(0).click();
        waitForFormSubmission(driver, ADD_BUTTON, formUrl, SHEET_NAME, spreadsheetRow);
        continueIfSimilarNamePrompt(driver, spreadsheetRow);
        if (updateReleaseAreaValidation) {
            ensureReleaseAreaInValidation(workbook, requestedName);
        }
    }

    private static void continueIfSimilarNamePrompt(WebDriver driver, int spreadsheetRow) {
        WebElement continueButton;
        try {
            continueButton = new WebDriverWait(driver, Duration.ofSeconds(5))
                    .until(currentDriver -> {
                        List<WebElement> buttons = currentDriver.findElements(CONTINUE_BUTTON);
                        if (buttons.size() > 1) {
                            throw new IllegalStateException(
                                    "Add Colony row " + spreadsheetRow
                                            + " found multiple similar-name Continue buttons.");
                        }
                        return buttons.size() == 1 && buttons.get(0).isDisplayed()
                                ? buttons.get(0)
                                : null;
                    });
        } catch (TimeoutException noSimilarNamePrompt) {
            return;
        }
        String continueUrl = driver.getCurrentUrl();
        continueButton.click();
        waitForFormSubmission(
                driver, CONTINUE_BUTTON, continueUrl, SHEET_NAME, spreadsheetRow, "Continue");
    }

    private static void navigateToShelterHome(WebDriver driver) {
        new WebDriverWait(driver, Duration.ofSeconds(15))
                .until(ExpectedConditions.elementToBeClickable(
                        By.cssSelector("a[href='/ss/']")))
                .click();
    }

    private static List<ReleaseArea> readReleaseAreas(WebDriver driver) {
        List<WebElement> rows = driver.findElements(
                By.cssSelector("table.sortable tbody tr"));
        List<ReleaseArea> releaseAreas = new ArrayList<>();
        for (int index = 0; index < rows.size(); index++) {
            WebElement row = rows.get(index);
            List<WebElement> areaLinks = row.findElements(
                    By.cssSelector("td[data-label='Release Area'] a"));
            List<WebElement> descriptions = row.findElements(
                    By.cssSelector("td[data-label='Description']"));
            if (areaLinks.size() != 1 || descriptions.size() != 1) {
                throw new IllegalStateException(
                        "Browse Release Areas row " + (index + 1)
                                + " did not contain exactly one Release Area and Description.");
            }
            String name = areaLinks.get(0).getText().trim();
            if (name.isEmpty()) {
                throw new IllegalStateException(
                        "Browse Release Areas row " + (index + 1)
                                + " has a blank Release Area name.");
            }
            releaseAreas.add(new ReleaseArea(name, descriptions.get(0).getText()));
        }
        return releaseAreas;
    }

    private static List<AreaMatch> findMatches(
            String requestedName,
            String requestedDescription,
            List<ReleaseArea> releaseAreas) {
        String normalizedDescription = normalize(requestedDescription);
        List<AreaMatch> matches = new ArrayList<>();
        for (ReleaseArea area : releaseAreas) {
            double nameSimilarity = similarity(requestedName, area.name);
            double descriptionSimilarity = similarity(requestedDescription, area.description);
            boolean missingDescription = normalizedDescription.isEmpty()
                    || normalize(area.description).isEmpty();
            boolean matching = missingDescription
                    ? nameSimilarity >= 0.95
                    : (nameSimilarity >= MIN_NAME_SIMILARITY
                                    && descriptionSimilarity >= MIN_DESCRIPTION_SIMILARITY)
                            || (descriptionSimilarity >= MIN_ADDRESS_SIMILARITY
                                    && nameSimilarity >= MIN_NAME_SIMILARITY_WITH_ADDRESS);
            if (matching) {
                double score = missingDescription
                        ? nameSimilarity
                        : nameSimilarity * 0.55 + descriptionSimilarity * 0.45;
                matches.add(new AreaMatch(area, score));
            }
        }
        matches.sort(Comparator.comparingDouble((AreaMatch match) -> match.score).reversed());
        return matches;
    }

    private static double similarity(String first, String second) {
        String normalizedFirst = normalize(first);
        String normalizedSecond = normalize(second);
        if (normalizedFirst.equals(normalizedSecond)) {
            return 1.0;
        }
        if (normalizedFirst.isEmpty() || normalizedSecond.isEmpty()) {
            return 0.0;
        }
        return Math.max(
                editSimilarity(normalizedFirst, normalizedSecond),
                tokenSimilarity(normalizedFirst, normalizedSecond));
    }

    private static String normalize(String value) {
        String normalized = Normalizer.normalize(value == null ? "" : value, Normalizer.Form.NFD)
                .replaceAll("\\p{M}+", "")
                .toLowerCase(Locale.ROOT)
                .replace("&", " and ")
                .replaceAll("\\b(street|str)\\b", " st ")
                .replaceAll("\\b(road)\\b", " rd ")
                .replaceAll("\\b(avenue)\\b", " ave ")
                .replaceAll("\\b(boulevard)\\b", " blvd ")
                .replaceAll("\\b(highway)\\b", " hwy ")
                .replaceAll("\\b(court)\\b", " ct ")
                .replaceAll("\\b(drive)\\b", " dr ")
                .replaceAll("\\b(lane)\\b", " ln ")
                .replaceAll("\\b(place)\\b", " pl ")
                .replaceAll("\\b(circle)\\b", " cir ")
                .replaceAll("[^a-z0-9]+", " ")
                .trim()
                .replaceAll("\\s+", " ");
        return normalized;
    }

    private static double editSimilarity(String first, String second) {
        int[] previous = new int[second.length() + 1];
        for (int index = 0; index <= second.length(); index++) {
            previous[index] = index;
        }
        for (int firstIndex = 1; firstIndex <= first.length(); firstIndex++) {
            int[] current = new int[second.length() + 1];
            current[0] = firstIndex;
            for (int secondIndex = 1; secondIndex <= second.length(); secondIndex++) {
                int substitutionCost = first.charAt(firstIndex - 1) == second.charAt(secondIndex - 1)
                        ? 0
                        : 1;
                current[secondIndex] = Math.min(
                        Math.min(current[secondIndex - 1] + 1, previous[secondIndex] + 1),
                        previous[secondIndex - 1] + substitutionCost);
            }
            previous = current;
        }
        int longestLength = Math.max(first.length(), second.length());
        return 1.0 - (double) previous[second.length()] / longestLength;
    }

    private static double tokenSimilarity(String first, String second) {
        Set<String> firstTokens = new HashSet<>(List.of(first.split(" ")));
        Set<String> secondTokens = new HashSet<>(List.of(second.split(" ")));
        Set<String> intersection = new HashSet<>(firstTokens);
        intersection.retainAll(secondTokens);
        Set<String> union = new HashSet<>(firstTokens);
        union.addAll(secondTokens);
        return union.isEmpty() ? 1.0 : (double) intersection.size() / union.size();
    }

    private static void ensureReleaseAreaInValidation(Workbook workbook, String releaseArea) {
        Sheet validationSheet = workbook.getSheet(RELEASE_VALIDATION_SHEET);
        if (validationSheet == null
                || !"Release Area".equalsIgnoreCase(
                        getCellValueAsString(getCell(validationSheet, 0, 0)).trim())) {
            throw new IllegalStateException(
                    "The workbook is missing the Release Area validation list.");
        }

        int lastAreaRow = 0;
        boolean areaExists = false;
        for (int rowIndex = 1; rowIndex <= validationSheet.getLastRowNum(); rowIndex++) {
            String existingArea = getCellValueAsString(getCell(validationSheet, rowIndex, 0)).trim();
            if (existingArea.equalsIgnoreCase(releaseArea.trim())) {
                areaExists = true;
            }
            if (!existingArea.isEmpty()) {
                lastAreaRow = rowIndex;
            }
        }

        if (!areaExists) {
            int newRowIndex = lastAreaRow + 1;
            Row row = validationSheet.getRow(newRowIndex);
            if (row == null) {
                row = validationSheet.createRow(newRowIndex);
            }
            Cell cell = row.getCell(0);
            if (cell == null) {
                cell = row.createCell(0);
            }
            cell.setCellValue(releaseArea.trim());
            lastAreaRow = newRowIndex;
        }

        Name namedRange = workbook.getName(RELEASE_AREA_RANGE);
        if (namedRange == null) {
            throw new IllegalStateException(
                    "The workbook is missing the " + RELEASE_AREA_RANGE + " named range.");
        }
        namedRange.setRefersToFormula(
                "'" + RELEASE_VALIDATION_SHEET + "'!$A$2:$A$" + (lastAreaRow + 1));
    }

    private static void replaceReleaseAreaReference(
            Sheet releaseInfoSheet, String requestedName, String actualName) {
        int areaColumn = getColumnIndexByHeader(releaseInfoSheet, "Release Area");
        String normalizedRequest = normalize(requestedName);
        for (int rowIndex = 1; rowIndex <= releaseInfoSheet.getLastRowNum(); rowIndex++) {
            Cell cell = getCell(releaseInfoSheet, rowIndex, areaColumn);
            if (normalize(getCellValueAsString(cell)).equals(normalizedRequest)) {
                cell.setCellValue(actualName);
            }
        }
    }

    private static int findColumnIndexByHeader(Sheet sheet, String header) {
        Row headerRow = sheet.getRow(0);
        if (headerRow != null) {
            for (Cell cell : headerRow) {
                if (header.equalsIgnoreCase(getCellValueAsString(cell).trim())) {
                    return cell.getColumnIndex();
                }
            }
        }
        return -1;
    }

    private static String value(Sheet sheet, int rowIndex, String header) {
        return getCellValueAsString(getCell(
                sheet, rowIndex, getColumnIndexByHeader(sheet, header)));
    }

    private static void setValue(Sheet sheet, int rowIndex, String header, String value) {
        int columnIndex = getColumnIndexByHeader(sheet, header);
        Row row = sheet.getRow(rowIndex);
        if (row == null) {
            row = sheet.createRow(rowIndex);
        }
        Cell cell = row.getCell(columnIndex);
        if (cell == null) {
            cell = row.createCell(columnIndex);
        }
        cell.setCellValue(value);
    }

    private static final class ReleaseArea {
        private final String name;
        private final String description;

        private ReleaseArea(String name, String description) {
            this.name = name;
            this.description = description;
        }
    }

    private static final class AreaMatch {
        private final ReleaseArea area;
        private final double score;

        private AreaMatch(ReleaseArea area, double score) {
            this.area = area;
            this.score = score;
        }
    }
}
