package prod;

import helpers.DateHelper;
import helpers.FormHelper;
import helpers.SpreadsheetRowHelper;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.DataValidation;
import org.apache.poi.ss.usermodel.DataValidationConstraint;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellReference;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.WebDriverWait;

import java.io.File;
import java.io.IOException;
import java.time.Duration;
import java.time.LocalDate;
import java.time.ZoneId;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Date;
import java.util.List;
import java.util.Map;
import java.util.TreeMap;

import static helpers.WorkflowSupport.*;

public final class ReleaseWorkflow {
    private static final String SHEET_NAME = "Release Info";
    private static final List<String> RELEASE_OUTCOMES = Arrays.asList(
            "Returned to owner",
            "Transferred to another agency",
            "Returned to field",
            "Other live outcome");
    private static final By ADD_BUTTON = By.cssSelector(
            "input[type='submit'][id='submit'][name='submit'][value='Add']");

    private ReleaseWorkflow() {
    }

    public static Sheet requireReleaseInfoSheet(Workbook workbook) {
        Sheet releaseSheet = workbook.getSheet(SHEET_NAME);
        if (releaseSheet == null) {
            throw new IllegalStateException(
                    "The workbook is missing its Release Info sheet.");
        }
        return releaseSheet;
    }

    public static boolean hasCatNames(Sheet releaseSheet, int rowIndex) {
        String names = getCellValueAsString(getCell(
                releaseSheet,
                rowIndex,
                getColumnIndexByHeader(releaseSheet, "Names or Codes (separate by ';')")));
        return !names.trim().isEmpty();
    }

    public static void prepareReleaseDates(
            Sheet releaseSheet,
            Sheet checkinSheet,
            Workbook workbook,
            File workbookFile) throws IOException {
        prepareReleaseDates(
                releaseSheet,
                checkinSheet,
                workbook,
                workbookFile,
                "Names or Codes (separate by ';')");
    }

    public static void prepareReleaseDates(
            Sheet releaseSheet,
            Sheet checkinSheet,
            Workbook workbook,
            File workbookFile,
            String checkinNamesHeader) throws IOException {
        int namesColumn = getColumnIndexByHeader(releaseSheet, "Names or Codes (separate by ';')");
        int releaseDateColumn = getColumnIndexByHeader(releaseSheet, "Date Released");
        Map<String, LocalDate> checkinDates = new TreeMap<>(String.CASE_INSENSITIVE_ORDER);
        Map<String, Integer> releaseRowsByName = new TreeMap<>(String.CASE_INSENSITIVE_ORDER);
        for (int rowIndex = 1; rowIndex <= releaseSheet.getLastRowNum(); rowIndex++) {
            String names = getCellValueAsString(getCell(releaseSheet, rowIndex, namesColumn));
            for (String animalName : splitNames(names)) {
                releaseRowsByName.putIfAbsent(animalName, rowIndex + 1);
            }
        }
        if (releaseRowsByName.isEmpty()) {
            return;
        }

        boolean changed = false;
        LocalDate today = LocalDate.now();
        int checkinNamesColumn = getColumnIndexByHeader(checkinSheet, checkinNamesHeader);
        for (int rowIndex = 1; rowIndex <= checkinSheet.getLastRowNum(); rowIndex++) {
            String names = getCellValueAsString(getCell(checkinSheet, rowIndex, checkinNamesColumn));
            List<String> animalNames = splitNames(names);
            if (animalNames.isEmpty()
                    || animalNames.stream().noneMatch(releaseRowsByName::containsKey)) {
                continue;
            }

            Cell checkinDateCell = getCell(checkinSheet, rowIndex, 7);
            LocalDate checkinDate = DateHelper.getCellValueAsDate(checkinDateCell);
            if (checkinDate == null) {
                String rawDate = getCellValueAsString(checkinDateCell).trim();
                if (!rawDate.isEmpty()) {
                    throw new IllegalArgumentException(
                            "New Intake - Check-In!H" + (rowIndex + 1)
                                    + " contains an invalid date needed to calculate Release Info dates.");
                }
                checkinDate = today;
                setDateCell(workbook, checkinSheet, rowIndex, 7, checkinDate);
                changed = true;
            }

            for (String animalName : animalNames) {
                LocalDate previousDate = checkinDates.putIfAbsent(animalName, checkinDate);
                if (previousDate != null && !previousDate.equals(checkinDate)) {
                    throw new IllegalArgumentException(
                            "New Intake - Check-In has conflicting dates for '" + animalName
                                    + "', which is listed on Release Info rows "
                                    + releaseRowsByName.get(animalName) + ".");
                }
            }
        }

        for (int rowIndex = 1; rowIndex <= releaseSheet.getLastRowNum(); rowIndex++) {
            String names = getCellValueAsString(getCell(releaseSheet, rowIndex, namesColumn));
            List<String> animalNames = splitNames(names);
            if (animalNames.isEmpty()) {
                continue;
            }

            LocalDate expectedDate = null;
            boolean allCatsHaveCheckinDates = true;
            for (String animalName : animalNames) {
                LocalDate checkinDate = checkinDates.get(animalName);
                if (checkinDate == null) {
                    allCatsHaveCheckinDates = false;
                    continue;
                }
                LocalDate catReleaseDate = checkinDate.plusDays(1);
                if (expectedDate != null && !expectedDate.equals(catReleaseDate)) {
                    throw new IllegalArgumentException(
                            "Release Info row " + (rowIndex + 1)
                                    + " combines cats with different Check-In dates. Split them into separate release rows.");
                }
                expectedDate = catReleaseDate;
            }

            Cell releaseDateCell = getCell(releaseSheet, rowIndex, releaseDateColumn);
            LocalDate releaseDate = DateHelper.getCellValueAsDate(releaseDateCell);
            if (releaseDate == null && !getCellValueAsString(releaseDateCell).trim().isEmpty()) {
                throw invalidReleaseDate(rowIndex, releaseDateColumn);
            }
            if (releaseDate != null) {
                if (expectedDate != null && !expectedDate.equals(releaseDate)) {
                    throw new IllegalArgumentException(
                            "Release Info!" + CellReference.convertNumToColString(releaseDateColumn)
                                    + (rowIndex + 1) + " must be one day after Check-In ("
                                    + expectedDate + ").");
                }
                continue;
            }
            if (!allCatsHaveCheckinDates || expectedDate == null) {
                throw new IllegalArgumentException(
                        "Release Info row " + (rowIndex + 1)
                                + " needs a matching Check-In date to calculate Date Released.");
            }
            setDateCell(workbook, releaseSheet, rowIndex, releaseDateColumn, expectedDate);
            changed = true;
        }

        if (changed) {
            SpreadsheetRowHelper.saveWorkbookNow(workbook, workbookFile);
        }
    }

    public static void createReleaseRecord(
            WebDriver driver, Sheet releaseSheet, int rowIndex) {
        createReleaseRecord(driver, releaseSheet, rowIndex, false);
    }

    public static void createReleaseRecord(
            WebDriver driver, Sheet releaseSheet, int rowIndex, boolean useDemoDateEntry) {
        int spreadsheetRow = rowIndex + 1;
        int countColumn = getColumnIndexByHeader(releaseSheet, "# of Cats");
        int namesColumn = getColumnIndexByHeader(releaseSheet, "Names or Codes (separate by ';')");
        int dateColumn = getColumnIndexByHeader(releaseSheet, "Date Released");
        int areaColumn = getColumnIndexByHeader(releaseSheet, "Release Area");
        int outcomeColumn = getColumnIndexByHeader(releaseSheet, "SAC Status");

        String numberCats = getCellValueAsString(getCell(releaseSheet, rowIndex, countColumn));
        int numCats;
        try {
            numCats = Integer.parseInt(numberCats.trim());
        } catch (NumberFormatException e) {
            throw new IllegalArgumentException(
                    "Release Info!" + CellReference.convertNumToColString(countColumn)
                            + spreadsheetRow + " must contain a whole-number cat count.", e);
        }
        List<String> catList = splitNames(
                getCellValueAsString(getCell(releaseSheet, rowIndex, namesColumn)));
        if (numCats <= 0 || catList.size() != numCats) {
            throw new IllegalArgumentException(
                    "Release Info row " + spreadsheetRow + " lists " + numCats
                            + " cats but contains " + catList.size() + " non-empty names.");
        }

        LocalDate releaseDate = DateHelper.getCellValueAsDate(
                getCell(releaseSheet, rowIndex, dateColumn));
        if (releaseDate == null) {
            throw invalidReleaseDate(rowIndex, dateColumn);
        }
        String releaseArea = getCellValueAsString(getCell(releaseSheet, rowIndex, areaColumn)).trim();
        if (releaseArea.isEmpty()) {
            throw new IllegalArgumentException(
                    "Release Info!" + CellReference.convertNumToColString(areaColumn)
                            + spreadsheetRow + " must specify a Release Area.");
        }
        String outcome = getCellValueAsString(getCell(releaseSheet, rowIndex, outcomeColumn)).trim();
        if (outcome.isEmpty()) {
            outcome = "Returned to field";
        }
        String selectedOutcome = null;
        for (String releaseOutcome : RELEASE_OUTCOMES) {
            if (releaseOutcome.equalsIgnoreCase(outcome)) {
                selectedOutcome = releaseOutcome;
                break;
            }
        }
        if (selectedOutcome == null) {
            throw new IllegalArgumentException(
                    "Release Info!" + CellReference.convertNumToColString(outcomeColumn)
                            + spreadsheetRow + " must be one of " + RELEASE_OUTCOMES + ".");
        }
        outcome = selectedOutcome;

        String sourceCell = "Release Info!" + CellReference.convertNumToColString(namesColumn)
                + spreadsheetRow;
        openAnimalFromCheckInSearch(driver, catList.get(0), sourceCell);
        openAnimalHistoryAddForm(
                driver,
                catList.get(0),
                "Release History",
                "release.php",
                "Add a Release Record").click();

        new WebDriverWait(driver, Duration.ofSeconds(10))
                .until(ExpectedConditions.visibilityOfElementLocated(By.name("aa1")));
        selectPersonFromAutocomplete(
                driver, "aa1", "aaa1", "a1", catList.get(0), "Release animal 1");
        WebElement firstAnimalField = driver.findElement(By.name("aa1"));
        String selectedFirstAnimal = firstAnimalField.getDomProperty("value");
        if (!catList.get(0).equals(selectedFirstAnimal == null ? "" : selectedFirstAnimal.trim())) {
            throw new IllegalStateException(
                    "The Release form's first animal is '" + selectedFirstAnimal
                            + "', but the first name in " + sourceCell + " is '"
                            + catList.get(0) + "'.");
        }
        for (int i = 1; i < numCats; i++) {
            driver.findElement(By.cssSelector(
                    "a[title='Add an additional animal to be checked in']")).click();
            int fieldNumber = i + 1;
            By animalField = By.name("aa" + fieldNumber);
            new WebDriverWait(driver, Duration.ofSeconds(10))
                    .until(ExpectedConditions.visibilityOfElementLocated(animalField));
            selectPersonFromAutocomplete(
                    driver,
                    "aa" + fieldNumber,
                    "aaa" + fieldNumber,
                    "a" + fieldNumber,
                    catList.get(i),
                    "Release animal " + fieldNumber);
        }

        WebElement dateField = driver.findElement(By.name("rd"));
        if (useDemoDateEntry) {
            DateHelper.enterDateText(driver, "rd", releaseDate, true);
        } else {
            DateHelper.selectDateFromPicker(driver, dateField, releaseDate);
        }
        FormHelper.selectByVisibleText(driver, "ra", releaseArea);
        FormHelper.selectByVisibleText(driver, "sacs", outcome);

        List<WebElement> addButtons = driver.findElements(ADD_BUTTON);
        if (addButtons.size() != 1 || !addButtons.get(0).isDisplayed()) {
            throw new IllegalStateException(
                    "Release Info row " + spreadsheetRow
                            + " expected exactly one visible Add Release submit button, but found "
                            + addButtons.size() + ".");
        }
        String formUrl = driver.getCurrentUrl();
        addButtons.get(0).click();
        waitForFormSubmission(driver, ADD_BUTTON, formUrl, SHEET_NAME, spreadsheetRow);
    }

    private static List<String> splitNames(String names) {
        List<String> catNames = new ArrayList<>();
        for (String name : names.split(";")) {
            if (!name.trim().isEmpty()) {
                catNames.add(name.trim());
            }
        }
        return catNames;
    }

    private static IllegalArgumentException invalidReleaseDate(int rowIndex, int columnIndex) {
        return new IllegalArgumentException(
                "Release Info!" + CellReference.convertNumToColString(columnIndex)
                        + (rowIndex + 1) + " must contain a valid Date Released.");
    }

    private static void setDateCell(
            Workbook workbook, Sheet sheet, int rowIndex, int columnIndex, LocalDate date) {
        Row row = sheet.getRow(rowIndex);
        if (row == null) {
            row = sheet.createRow(rowIndex);
        }
        Cell cell = row.getCell(columnIndex);
        if (cell == null) {
            cell = row.createCell(columnIndex);
        }
        CellStyle dateStyle = workbook.createCellStyle();
        if (cell.getCellStyle() != null) {
            dateStyle.cloneStyleFrom(cell.getCellStyle());
        }
        dateStyle.setDataFormat(workbook.createDataFormat().getFormat("mm/dd/yyyy"));
        cell.setCellStyle(dateStyle);
        cell.setCellValue(Date.from(date.atStartOfDay(ZoneId.systemDefault()).toInstant()));
    }
}
