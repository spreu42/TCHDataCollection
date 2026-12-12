package demo;

import helpers.DateHelper;
import helpers.FormHelper;
import org.openqa.selenium.By;
import org.openqa.selenium.JavascriptExecutor;
import org.openqa.selenium.Keys;
import org.openqa.selenium.StaleElementReferenceException;
import org.openqa.selenium.TimeoutException;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.Select;
import org.openqa.selenium.support.ui.WebDriverWait;

import org.apache.poi.ss.usermodel.*;

import java.time.Duration;
import java.time.LocalDate;
import java.util.ArrayList;
import java.util.List;


import static helpers.WorkflowSupport.*;

// UNTESTED: this demo workflow has not been run against the demo site; verify the selectors and flow first.
public final class DiagnosticsWorkflowDM {
    private static final String HISTORY_NAME = "Diagnostic Test History";
    private static final String ADD_RECORD_TITLE = "Add a Diagnostic Test Record";

    public static void addDiagnostics(WebDriver driver, Sheet diagSheet, int rowIndex) {
        int spreadsheetRow = rowIndex + 1;
        String catName = getCellValueAsString(getCell(diagSheet, rowIndex, 0)).trim();
        String neededOrGiven = getCellValueAsString(getCell(diagSheet, rowIndex, 1)).trim();
        LocalDate testDate = DateHelper.getCellValueAsDate(getCell(diagSheet, rowIndex, 2));
        String testType = getCellValueAsString(getCell(diagSheet, rowIndex, 3)).trim();
        String result = getCellValueAsString(getCell(diagSheet, rowIndex, 4)).trim();
        String vet = getCellValueAsString(getCell(diagSheet, rowIndex, 5));
        String vetClinic = getCellValueAsString(getCell(diagSheet, rowIndex, 6));
        String genComments = getCellValueAsString(getCell(diagSheet, rowIndex, 7));
        String hidComments = getCellValueAsString(getCell(diagSheet, rowIndex, 8));

        if (!"Needed".equalsIgnoreCase(neededOrGiven) && !"Given".equalsIgnoreCase(neededOrGiven)) {
            throw new IllegalArgumentException(
                    "Diagnostics!B" + spreadsheetRow + " must be either 'Needed' or 'Given'.");
        }
        if (testDate == null) {
            throw new IllegalArgumentException(
                    "Diagnostics!C" + spreadsheetRow + " must contain a valid date.");
        }
        if (testType.isEmpty()) {
            throw new IllegalArgumentException(
                    "Diagnostics!D" + spreadsheetRow + " must contain a test.");
        }

        openAnimalFromSearch(driver, catName, "Diagnostics!A" + spreadsheetRow);
        WebElement addRecordLink = openDiagnosticHistory(driver, catName);

        // A Given row completes the matching Needed entry when one exists; otherwise it adds a new record.
        WebElement neededRecordLink = "Given".equalsIgnoreCase(neededOrGiven)
                ? findDateNeededDiagnosticLink(driver, testType, spreadsheetRow)
                : null;
        boolean updatingNeededRecord = neededRecordLink != null;
        if (updatingNeededRecord) {
            neededRecordLink.click();
            WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
            wait.until(ExpectedConditions.urlContains("/dia/update.php?id="));
            wait.until(ExpectedConditions.visibilityOfElementLocated(By.name("gd")));
            WebElement neededDateField = wait.until(
                    ExpectedConditions.visibilityOfElementLocated(By.name("nd")));
            neededDateField.clear();
            neededDateField.sendKeys(Keys.TAB);
        } else {
            addRecordLink.click();
        }

        boolean enteringNeededDate = "Needed".equalsIgnoreCase(neededOrGiven);
        DateHelper.enterDateText(driver, enteringNeededDate ? "nd" : "gd", testDate, true);

        if (!updatingNeededRecord) {
            FormHelper.selectByVisibleText(driver, "t", testType);
        }
        if (!result.isEmpty()) {
            // The Result options are loaded by the Test dropdown's onchange handler.
            if (updatingNeededRecord) {
                WebElement testField = driver.findElement(By.name("t"));
                ((JavascriptExecutor) driver).executeScript(
                        "arguments[0].dispatchEvent(new Event('change', { bubbles: true }));",
                        testField);
            }
            new WebDriverWait(driver, Duration.ofSeconds(10)).until(currentDriver -> {
                try {
                    return new Select(currentDriver.findElement(By.name("r"))).getOptions().size() > 1;
                } catch (StaleElementReferenceException e) {
                    return false;
                }
            });
            selectDiagnosticResult(driver, result, testType, spreadsheetRow);
        }
        FormHelper.selectOptionalDropdown(driver, "v", vet);
        FormHelper.selectOptionalDropdown(driver, "vc", vetClinic);
        if (updatingNeededRecord && !genComments.trim().isEmpty()) {
            driver.findElement(By.name("gc")).clear();
        }
        if (updatingNeededRecord && !hidComments.trim().isEmpty()) {
            driver.findElement(By.name("hc")).clear();
        }
        FormHelper.enterText(driver, "gc", genComments);
        FormHelper.enterText(driver, "hc", hidComments);
        String submitLabel = updatingNeededRecord ? "Update" : "Add";
        By submitButton = By.cssSelector("input[type='submit'][value='" + submitLabel + "']");
        String formUrl = driver.getCurrentUrl();
        driver.findElement(submitButton).click();
        waitForFormSubmission(
                driver, submitButton, formUrl, "Diagnostics", spreadsheetRow, submitLabel);
    }

    private static void selectDiagnosticResult(
            WebDriver driver, String result, String testType, int spreadsheetRow) {
        String normalizedResult = normalizeWhitespace(result);
        Select resultDropdown = new Select(driver.findElement(By.name("r")));
        for (WebElement option : resultDropdown.getOptions()) {
            if (!normalizedResult.equals(normalizeWhitespace(option.getText()))) {
                continue;
            }
            String optionValue = option.getAttribute("value");
            if (optionValue == null || optionValue.trim().isEmpty()) {
                break;
            }
            resultDropdown.selectByValue(optionValue);
            return;
        }
        throw new IllegalArgumentException(
                "Diagnostics!E" + spreadsheetRow + " contains a result that is not available for test '"
                        + testType + "': '" + result + "'.");
    }

    private static String normalizeWhitespace(String value) {
        return value.trim().replaceAll("\\s+", " ");
    }

    // Prefers the profile's direct link button and falls back to the history dropdown.
    private static WebElement openDiagnosticHistory(WebDriver driver, String catName) {
        By directLink = By.cssSelector(
                "img[alt='" + HISTORY_NAME + "'][title='" + HISTORY_NAME
                        + "'][src='/i/p/diagnostic.gif']");
        List<WebElement> directLinks = driver.findElements(directLink);
        if (directLinks.isEmpty() || !directLinks.get(0).isDisplayed()) {
            return openAnimalHistoryAddForm(
                    driver, catName, HISTORY_NAME, "diagnostic.php", ADD_RECORD_TITLE);
        }

        directLinks.get(0).click();
        By addRecordControl = By.cssSelector(
                "[title='" + ADD_RECORD_TITLE + "'], [alt='" + ADD_RECORD_TITLE + "']");
        try {
            return new WebDriverWait(driver, Duration.ofSeconds(10))
                    .until(ExpectedConditions.elementToBeClickable(addRecordControl));
        } catch (TimeoutException e) {
            printPageSnapshot(driver, HISTORY_NAME + " navigation for '" + catName + "'");
            throw new IllegalStateException(
                    "Opened " + HISTORY_NAME + " for animal '" + catName
                            + "', but the '" + ADD_RECORD_TITLE + "' control did not appear. Current URL: "
                            + driver.getCurrentUrl(),
                    e);
        }
    }

    private static WebElement findDateNeededDiagnosticLink(
            WebDriver driver, String testType, int spreadsheetRow) {
        List<WebElement> matchingLinks = new ArrayList<>();
        for (WebElement row : driver.findElements(By.cssSelector("tbody tr"))) {
            List<WebElement> testLabels = row.findElements(By.cssSelector("td[data-label='Test']"));
            List<WebElement> neededDates =
                    row.findElements(By.cssSelector("td[data-label='Date Needed']"));
            if (testLabels.isEmpty()
                    || neededDates.isEmpty()
                    || !testType.equalsIgnoreCase(testLabels.get(0).getText().trim())
                    || neededDates.get(0).getText().trim().isEmpty()) {
                continue;
            }

            List<WebElement> recordLinks = row.findElements(By.cssSelector("td[data-label='#'] a"));
            if (recordLinks.size() != 1) {
                throw new IllegalStateException(
                        "Diagnostics row " + spreadsheetRow + " matched test '" + testType
                                + "' with a Date Needed date, but did not have exactly one record link.");
            }
            matchingLinks.add(recordLinks.get(0));
        }

        if (matchingLinks.size() > 1) {
            throw new IllegalStateException(
                    "Diagnostics row " + spreadsheetRow + " found multiple '" + testType
                            + "' history entries with Date Needed dates.");
        }
        return matchingLinks.isEmpty() ? null : matchingLinks.get(0);
    }
}
