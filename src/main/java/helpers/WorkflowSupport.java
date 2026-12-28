package helpers;

import helpers.DateHelper;
import helpers.AutocompleteHelper;
import helpers.FormHelper;
import org.openqa.selenium.By;
import org.openqa.selenium.JavascriptExecutor;
import org.openqa.selenium.Keys;
import org.openqa.selenium.NoAlertPresentException;
import org.openqa.selenium.OutputType;
import org.openqa.selenium.StaleElementReferenceException;
import org.openqa.selenium.TakesScreenshot;
import org.openqa.selenium.TimeoutException;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.Select;
import org.openqa.selenium.support.ui.WebDriverWait;

import org.apache.poi.ss.usermodel.*;

import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.time.Duration;
import java.util.List;
import java.util.Map;


public final class WorkflowSupport {
    public static void selectPersonFromAutocomplete(
            WebDriver driver,
            String inputName,
            String suggestionListId,
            String linkedFieldName,
            String personName,
            String fieldLabel) {
        String normalizedName = personName == null ? "" : personName.trim();
        if (normalizedName.isEmpty()) {
            driver.findElement(By.name(inputName)).clear();
            return;
        }

        WebElement input = driver.findElements(By.name(inputName)).stream()
                .filter(WebElement::isDisplayed)
                .findFirst()
                .orElseGet(() -> driver.findElement(By.name(inputName)));
        input.click();
        input.clear();
        input.sendKeys(Keys.chord(Keys.CONTROL, "a"), Keys.DELETE);
        input.sendKeys(normalizedName.substring(0, 1));
        if (normalizedName.length() > 1) {
            input.sendKeys(normalizedName.substring(1));
        }
        ((JavascriptExecutor) driver).executeScript(
                "arguments[0].dispatchEvent(new KeyboardEvent('keyup', {bubbles:true}));"
                        + "if (typeof arguments[0].onkeyup === 'function') { arguments[0].onkeyup(); }",
                input);

        By suggestions = By.cssSelector(
                "#" + suggestionListId + " a, "
                        + "a[href*=\"setField(\"][href*=\"'" + inputName + "'\"]");
        try {
            AutocompleteHelper.selectMatchingSuggestion(
                    driver, suggestions, normalizedName, fieldLabel + " from the site's suggestions");
        } catch (IllegalStateException e) {
            boolean isAnimalField = fieldLabel != null && fieldLabel.toLowerCase().contains("animal");
            String friendlyMessage = isAnimalField
                    ? "'" + normalizedName + "' was not found in iShelters (" + fieldLabel + ")."
                    : "'" + normalizedName + "' was not found as an existing caretaker/person in iShelters ("
                            + fieldLabel + "). Check the spelling or add them on 'Add New Person'.";
            System.err.println("[Check-In] " + friendlyMessage);
            String inputValue = input.getDomProperty("value");
            String containerHtml = String.valueOf(((JavascriptExecutor) driver).executeScript(
                    "var el = document.getElementById(arguments[0]);"
                            + "return el ? el.innerHTML.slice(0, 400) : '<missing #' + arguments[0] + '>';",
                    suggestionListId));
            throw new IllegalStateException(
                    friendlyMessage + " " + e.getMessage()
                            + " (input='" + inputValue + "', #" + suggestionListId + "=" + containerHtml + ")",
                    e);
        }

        try {
            new WebDriverWait(driver, Duration.ofSeconds(10)).until(currentDriver -> {
                String selectedName = currentDriver.findElement(By.name(inputName))
                        .getDomProperty("value");
                String linkedId = currentDriver.findElement(By.name(linkedFieldName))
                        .getDomProperty("value");
                return normalizedName.equalsIgnoreCase(
                                selectedName == null ? "" : selectedName.trim())
                        && linkedId != null
                        && !linkedId.trim().isEmpty();
            });
        } catch (TimeoutException e) {
            throw new IllegalStateException(
                    "Selected '" + normalizedName + "' for " + fieldLabel
                            + ", but the linked record ID in '" + linkedFieldName
                            + "' was not populated.",
                    e);
        }
    }

    public static String requireEnvironmentVariable(String name) {
        String value = System.getenv(name);
        if (value == null || value.trim().isEmpty()) {
            throw new IllegalStateException("Required environment variable is not set: " + name);
        }
        return value;
    }

    public static void openAnimalFromSearch(WebDriver driver, String animalName, String sourceCell) {
        openAnimalFromSearch(driver, animalName, sourceCell, false, false);
    }

    public static void openAnimalFromSearch(
            WebDriver driver, String animalName, String sourceCell, boolean allowNoneLocation) {
        openAnimalFromSearch(driver, animalName, sourceCell, false, allowNoneLocation);
    }

    public static String openAnimalFromCheckInSearch(
            WebDriver driver, String animalName, String sourceCell) {
        return openAnimalFromSearch(driver, animalName, sourceCell, true, false, false);
    }

    public static String openAnimalForMove(
            WebDriver driver, String animalName, String sourceCell) {
        return openAnimalFromSearch(driver, animalName, sourceCell, false, false, true);
    }

    private static String openAnimalFromSearch(
            WebDriver driver,
            String animalName,
            String sourceCell,
            boolean checkInSearch,
            boolean allowNoneLocation) {
        return openAnimalFromSearch(
                driver, animalName, sourceCell, checkInSearch, allowNoneLocation, false);
    }

    private static String openAnimalFromSearch(
            WebDriver driver,
            String animalName,
            String sourceCell,
            boolean checkInSearch,
            boolean allowNoneLocation,
            boolean allowAnyActiveMoveLocation) {
        String normalizedName = animalName == null ? "" : animalName.trim();
        if (normalizedName.isEmpty()) {
            throw new IllegalArgumentException("Animal name is blank in " + sourceCell + ".");
        }

        WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
        By searchFieldLocator = By.id("s");
        wait.until(ExpectedConditions.visibilityOfElementLocated(searchFieldLocator));
        wait.until(currentDriver -> {
            try {
                WebElement searchField = currentDriver.findElement(searchFieldLocator);
                searchField.clear();
                searchField.sendKeys(normalizedName);
                return true;
            } catch (StaleElementReferenceException e) {
                return false;
            }
        });

        By suggestions = By.cssSelector("#sa a, #sa button, #sa [role='option'], #sa li");
        AutocompleteHelper.selectMatchingSuggestion(
                driver, suggestions, normalizedName, "Quick Search for " + sourceCell);
        wait.until(ExpectedConditions.presenceOfElementLocated(By.name("history")));

        By currentLocationLocator = By.cssSelector("#r > span#t + span");
        WebElement currentLocationElement;
        try {
            currentLocationElement = wait.until(
                    ExpectedConditions.presenceOfElementLocated(currentLocationLocator));
        } catch (TimeoutException e) {
            throw new IllegalStateException(
                    "Could not verify Current/Last Location for cat '" + normalizedName
                            + "' from " + sourceCell + ".",
                    e);
        }

        String currentLocation = currentLocationElement.getDomProperty("textContent");
        String trimmedLocation = currentLocation == null ? "" : currentLocation.trim();
        boolean approvedLocation = RulesHelper.isApprovedExistingCatLocation(currentLocation);
        boolean returnedCatOnCheckIn = checkInSearch
                && RulesHelper.isReturnedCatLocation(currentLocation);
        boolean newlyAddedBlankLocationOnCheckIn = checkInSearch
                && (trimmedLocation.isEmpty() || "None".equalsIgnoreCase(trimmedLocation));
        boolean tnrNoneLocation = allowNoneLocation && "None".equalsIgnoreCase(trimmedLocation);
        boolean validMoveLocation = allowAnyActiveMoveLocation
                && !trimmedLocation.isEmpty()
                && !"None".equalsIgnoreCase(trimmedLocation)
                && !RulesHelper.isReturnedCatLocation(currentLocation);
        if (!approvedLocation
                && !returnedCatOnCheckIn
                && !newlyAddedBlankLocationOnCheckIn
                && !tnrNoneLocation
                && !validMoveLocation) {
            String displayedLocation = currentLocation == null || currentLocation.trim().isEmpty()
                    ? "<blank>"
                    : currentLocation.trim();
            throw new IllegalStateException(
                    "Refusing to update cat '" + normalizedName + "' from " + sourceCell
                            + ": Current/Last Location is '" + displayedLocation
                            + "'. Approved locations: " + RulesHelper.getApprovedExistingCatLocations());
        }
        return currentLocation == null ? "" : currentLocation.trim();
    }

    public static Cell getCell(Sheet sheet, int rowIndex, int columnIndex) {
        Row row = sheet.getRow(rowIndex);
        return row == null ? null : row.getCell(columnIndex);
    }

    public static int getColumnIndexByHeader(Sheet sheet, String header) {
        Row headerRow = sheet.getRow(0);
        if (headerRow != null) {
            for (Cell cell : headerRow) {
                if (header.equalsIgnoreCase(getCellValueAsString(cell).trim())) {
                    return cell.getColumnIndex();
                }
            }
        }
        throw new IllegalArgumentException(
                "Sheet '" + sheet.getSheetName() + "' is missing the required column '" + header + "'.");
    }

    public static boolean hasData(Sheet sheet, int rowIndex) {
        Cell firstCell = getCell(sheet, rowIndex, 0);
        return firstCell != null && !getCellValueAsString(firstCell).trim().isEmpty();
    }

    public static String getCellValueAsString(Cell cell) {
        if (cell == null) {
            return "";
        }
        switch (cell.getCellType()) {
            case STRING:
                return cell.getStringCellValue();
            case NUMERIC:
                if (DateHelper.isDateCell(cell)) {
                    return DateHelper.formatCellDate(cell);
                } else {
                    double numValue = cell.getNumericCellValue();
                    if (numValue == (long) numValue) {
                        return String.format("%d", (long) numValue);
                    } else {
                        return String.format("%s", numValue);
                    }
                }
            case BOOLEAN:
                return String.valueOf(cell.getBooleanCellValue());
            case BLANK:
                return "";
            default:
                return "";
        }
    }

    public static boolean hasMedicalRecordData(Sheet sheet, String sheetName, int rowIndex) {
        if (!hasData(sheet, rowIndex)) {
            return false;
        }

        String animalName = getCellValueAsString(getCell(sheet, rowIndex, 0)).trim();
        if ("All Fields".equalsIgnoreCase(animalName)) {
            System.err.println("Skipping " + sheetName + " row " + (rowIndex + 1)
                    + ": column A contains the 'All Fields' template placeholder, not an animal name.");
            return false;
        }

        return true;
    }

    public static boolean hasPrescriptionData(Sheet sheet, int rowIndex) {
        String animalName = getCellValueAsString(getCell(sheet, rowIndex, 0)).trim();
        if (animalName.isEmpty()) {
            return false;
        }
        if ("All Fields".equalsIgnoreCase(animalName)) {
            System.err.println("Skipping Prescriptions row " + (rowIndex + 1)
                    + ": the animal-name cell contains the 'All Fields' template placeholder.");
            return false;
        }
        return true;
    }

    public static WebElement openAnimalHistoryAddForm(
            WebDriver driver,
            String animalName,
            String historyName,
            String historyRoute,
            String addRecordTitle) {
        WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
        Select historyDropdown = new Select(
                wait.until(ExpectedConditions.visibilityOfElementLocated(By.cssSelector("select.history"))));
        WebElement historyOption = historyDropdown.getOptions().stream()
                .filter(option -> historyName.equals(option.getText().trim()))
                .findFirst()
                .orElseThrow(() -> new IllegalStateException(
                        "The history dropdown has no " + historyName
                                + " option for animal '" + animalName + "'."));
        String historyUrl = historyOption.getAttribute("value");
        if (historyUrl == null || !historyUrl.startsWith(historyRoute + "?id=")) {
            throw new IllegalStateException(
                    "The " + historyName + " option has an unexpected destination for animal '"
                            + animalName + "': " + historyUrl);
        }
        historyDropdown.selectByVisibleText(historyName);

        By addRecordControl = By.cssSelector(
                "[title='" + addRecordTitle + "'], [alt='" + addRecordTitle + "']");
        try {
            wait.until(ExpectedConditions.urlContains(historyUrl));
            return wait.until(ExpectedConditions.elementToBeClickable(addRecordControl));
        } catch (TimeoutException e) {
            printPageSnapshot(driver, historyName + " navigation for '" + animalName + "'");
            throw new IllegalStateException(
                    "Opened " + historyName + " for animal '" + animalName
                            + "', but the '" + addRecordTitle + "' control did not appear. Current URL: "
                            + driver.getCurrentUrl(),
                    e);
        }
    }

    public static boolean hasCheckInCatNames(Sheet checkinSheet, int rowIndex) {
        Cell namesCell = getCell(checkinSheet, rowIndex, 1);
        return namesCell != null && !getCellValueAsString(namesCell).trim().isEmpty();
    }

    public static void waitForFormSubmission(WebDriver driver, By submitButton, String formUrl,
            String workflowName, int spreadsheetRow) {
        waitForFormSubmission(driver, submitButton, formUrl, workflowName, spreadsheetRow, "Add");
    }

    public static void waitForFormSubmission(WebDriver driver, By submitButton, String formUrl,
            String workflowName, int spreadsheetRow, String action) {
        try {
            new WebDriverWait(driver, Duration.ofSeconds(15)).until(currentDriver -> {
                if (!formUrl.equals(currentDriver.getCurrentUrl())) {
                    return true;
                }
                try {
                    return currentDriver.findElements(submitButton).stream()
                            .noneMatch(WebElement::isDisplayed);
                } catch (StaleElementReferenceException e) {
                    return false;
                }
            });
        } catch (TimeoutException e) {
            throw new IllegalStateException(
                    workflowName + " row " + spreadsheetRow
                            + " was not confirmed after clicking " + action + ". Current URL: "
                            + driver.getCurrentUrl(),
                    e);
        }
    }

    public static void waitForFormSubmission(WebDriver driver, WebElement submitButton, String formUrl,
            String workflowName, int spreadsheetRow, String action) {
        try {
            new WebDriverWait(driver, Duration.ofSeconds(15)).until(currentDriver -> {
                if (!formUrl.equals(currentDriver.getCurrentUrl())) {
                    return true;
                }
                try {
                    return !submitButton.isDisplayed();
                } catch (StaleElementReferenceException e) {
                    return true;
                }
            });
        } catch (TimeoutException e) {
            throw new IllegalStateException(
                    workflowName + " row " + spreadsheetRow
                            + " was not confirmed after clicking " + action + ". Current URL: "
                            + driver.getCurrentUrl(),
                    e);
        }
    }

    public static void recoverAfterWorkflowFailure(WebDriver driver, String animalSearchUrl) {
        try {
            driver.switchTo().alert().dismiss();
        } catch (NoAlertPresentException ignored) {
            // No blocking browser alert is present.
        }

        driver.navigate().to(animalSearchUrl);
        new WebDriverWait(driver, Duration.ofSeconds(10))
                .until(ExpectedConditions.visibilityOfElementLocated(By.id("s")));
    }

    public static void printPageSnapshot(WebDriver driver, String label) {
        Object text = ((JavascriptExecutor) driver).executeScript(
                "var c = document.getElementById('content') || document.body;" +
                        "return c.innerText.substring(0, 5000);");
        System.err.println("[Page debug] " + label + ": title='" + driver.getTitle()
                + "', url=" + driver.getCurrentUrl());
        System.err.println("[Page debug] content text:\n" + text);
    }

    public static Path captureScreenshot(WebDriver driver, String label) throws IOException {
        Path screenshotDirectory = Paths.get(
                System.getProperty("java.io.tmpdir"), "tch-workflow-failures");
        Files.createDirectories(screenshotDirectory);
        String fileName = label.replaceAll("[^A-Za-z0-9.-]", "-")
                + "-" + System.currentTimeMillis() + ".png";
        Path screenshotPath = screenshotDirectory.resolve(fileName);
        Files.write(screenshotPath, ((TakesScreenshot) driver).getScreenshotAs(OutputType.BYTES));
        return screenshotPath;
    }
}
