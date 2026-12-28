package prod;

import helpers.DateHelper;
import helpers.FormHelper;
import helpers.WorkflowSupport;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.Select;
import org.openqa.selenium.support.ui.WebDriverWait;

import java.time.Duration;
import java.time.LocalDate;
import java.util.ArrayList;
import java.util.List;

public final class MoveWorkflow {
    private static final int CAT_COUNT_COLUMN = 0;
    private static final int CAT_NAME_COLUMN = 1;
    private static final int CURRENTLY_WITH_COLUMN = 2;
    private static final int DATE_MOVED_COLUMN = 3;
    private static final int MOVED_BY_COLUMN = 4;
    private static final int LOCATION_COLUMN = 5;
    private static final int SUB_LOCATION_COLUMN = 6;
    private static final int GENERAL_COMMENTS_COLUMN = 7;
    private static final int HIDDEN_COMMENTS_COLUMN = 8;

    private static final String DEFAULT_MOVED_BY = "Data Collection";
    private static final String O_STREET_SHELTER = "\"O\" Street Shelter";
    private static final String OTHER_VET = "Other  Vet";

    private MoveWorkflow() {
    }

    public static boolean hasData(Sheet sheet, int rowIndex) {
        Row row = sheet.getRow(rowIndex);
        if (row == null) {
            return false;
        }
        for (int col = CAT_COUNT_COLUMN; col <= HIDDEN_COMMENTS_COLUMN; col++) {
            if (!WorkflowSupport.getCellValueAsString(row.getCell(col)).trim().isEmpty()) {
                return true;
            }
        }
        return false;
    }

    public static void moveExistingCat(WebDriver driver, Sheet movesSheet, int rowIndex) {
        int spreadsheetRow = rowIndex + 1;
        String sourceCell = "Existing Cat Moves row " + spreadsheetRow;
        String rawCatCount = getValue(movesSheet, rowIndex, CAT_COUNT_COLUMN).trim();
        int numCats;
        try {
            numCats = Integer.parseInt(rawCatCount);
        } catch (NumberFormatException e) {
            throw new IllegalArgumentException(
                    sourceCell + " must include a whole-number # of Cats.", e);
        }
        String rawCatNames = getValue(movesSheet, rowIndex, CAT_NAME_COLUMN).trim();
        List<String> catList = new ArrayList<>();
        for (String name : rawCatNames.split(";")) {
            String trimmed = name.trim();
            if (!trimmed.isEmpty()) {
                catList.add(trimmed);
            }
        }
        if (numCats <= 0 || catList.size() != numCats) {
            throw new IllegalArgumentException(
                    sourceCell + " lists " + numCats
                            + " cats but contains " + catList.size() + " non-empty names.");
        }

        String currentlyWith = getValue(movesSheet, rowIndex, CURRENTLY_WITH_COLUMN).trim();
        LocalDate dateMoved = DateHelper.getCellValueAsDate(
                WorkflowSupport.getCell(movesSheet, rowIndex, DATE_MOVED_COLUMN));
        if (dateMoved == null) {
            throw new IllegalArgumentException(
                    sourceCell + " must include a valid Date Moved.");
        }
        if (dateMoved.isAfter(LocalDate.now())) {
            throw new IllegalArgumentException(
                    sourceCell + " has a future Date Moved (" + dateMoved
                            + "). Moves cannot happen as of a future date.");
        }

        String movedBy = getValue(movesSheet, rowIndex, MOVED_BY_COLUMN).trim();
        if (movedBy.isEmpty()) {
            movedBy = DEFAULT_MOVED_BY;
        }

        String location = getValue(movesSheet, rowIndex, LOCATION_COLUMN).trim();
        if (location.isEmpty()) {
            throw new IllegalArgumentException(
                    sourceCell + " must include a Location.");
        }
        if ("Q Street Shelter".equalsIgnoreCase(location)) {
            throw new IllegalArgumentException(
                    sourceCell + " cannot use 'Q Street Shelter' because that location is no longer used.");
        }

        String subLocation = getValue(movesSheet, rowIndex, SUB_LOCATION_COLUMN).trim();
        boolean isOStreet = O_STREET_SHELTER.equalsIgnoreCase(location);
        boolean isOtherVet = isOtherVetLocation(location);
        if (isOStreet && subLocation.isEmpty()) {
            throw new IllegalArgumentException(
                    sourceCell + " must include a Sub-Location when Location is '\"O\" Street Shelter'.");
        }

        String genComments = getValue(movesSheet, rowIndex, GENERAL_COMMENTS_COLUMN);
        String hidComments = getValue(movesSheet, rowIndex, HIDDEN_COMMENTS_COLUMN);

        for (String catName : catList) {
            moveSingleCat(
                    driver,
                    catName,
                    currentlyWith,
                    dateMoved,
                    movedBy,
                    location,
                    subLocation,
                    isOStreet,
                    isOtherVet,
                    genComments,
                    hidComments,
                    spreadsheetRow,
                    sourceCell);
        }
    }

    private static void moveSingleCat(
            WebDriver driver,
            String catName,
            String currentlyWith,
            LocalDate dateMoved,
            String movedBy,
            String location,
            String subLocation,
            boolean isOStreet,
            boolean isOtherVet,
            String genComments,
            String hidComments,
            int spreadsheetRow,
            String sourceCell) {
        WorkflowSupport.openAnimalForMove(
                driver, catName, "Existing Cat Moves!A" + spreadsheetRow);

        WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
        WebElement historySelect = wait.until(
                ExpectedConditions.elementToBeClickable(By.cssSelector("select.history")));
        new Select(historySelect).selectByVisibleText("Movement History");

        By addMovementButton = By.cssSelector("img[src='/i/add.gif'][alt='Add a Movement']");
        wait.until(ExpectedConditions.elementToBeClickable(addMovementButton)).click();
        wait.until(ExpectedConditions.visibilityOfElementLocated(By.name("sd")));

        if (!currentlyWith.isEmpty()) {
            WorkflowSupport.selectPersonFromAutocomplete(
                    driver, "cw", "cwa", "p", currentlyWith, "Currently With");
        }

        DateHelper.selectDateFromPicker(driver, driver.findElement(By.name("sd")), dateMoved);
        FormHelper.selectByVisibleText(driver, "ap", movedBy);
        selectLocationOption(driver, location);

        if (isOStreet || (isOtherVet && !subLocation.isEmpty())) {
            selectSubLocationOption(driver, subLocation, sourceCell);
        }

        if (!genComments.trim().isEmpty()) {
            FormHelper.enterText(driver, "gc", genComments);
        }
        if (!hidComments.trim().isEmpty()) {
            FormHelper.enterText(driver, "hc", hidComments);
        }

        By addButton = By.cssSelector(
                "div[id='content'] input[type='submit'][id='submit'][value='Add']");
        String formUrl = driver.getCurrentUrl();
        driver.findElement(addButton).click();
        WorkflowSupport.waitForFormSubmission(
                driver, addButton, formUrl, "Existing Cat Moves", spreadsheetRow);
    }

    private static void selectLocationOption(WebDriver driver, String location) {
        Select select = new Select(driver.findElement(By.name("l")));
        String normalizedTarget = normalizeSpaces(location);
        for (WebElement option : select.getOptions()) {
            if (normalizeSpaces(option.getText()).equalsIgnoreCase(normalizedTarget)) {
                select.selectByVisibleText(option.getText().trim());
                return;
            }
        }
        select.selectByVisibleText(location);
    }

    private static void selectSubLocationOption(
            WebDriver driver, String subLocation, String sourceCell) {
        WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
        wait.until(currentDriver -> {
            Select select = new Select(currentDriver.findElement(By.name("sl")));
            for (WebElement option : select.getOptions()) {
                if (option.getText().trim().equalsIgnoreCase(subLocation)) {
                    option.click();
                    return true;
                }
            }
            return false;
        });
        String selected = new Select(driver.findElement(By.name("sl")))
                .getFirstSelectedOption().getText().trim();
        if (!selected.equalsIgnoreCase(subLocation)) {
            throw new IllegalStateException(
                    sourceCell + " could not select Sub-Location '" + subLocation + "'.");
        }
    }

    private static boolean isOtherVetLocation(String location) {
        return OTHER_VET.equalsIgnoreCase(location)
                || "Other Vet".equalsIgnoreCase(normalizeSpaces(location));
    }

    private static String normalizeSpaces(String value) {
        return value == null ? "" : value.trim().replaceAll("\\s+", " ");
    }

    private static String getValue(Sheet sheet, int rowIndex, int columnIndex) {
        return WorkflowSupport.getCellValueAsString(
                WorkflowSupport.getCell(sheet, rowIndex, columnIndex));
    }
}
