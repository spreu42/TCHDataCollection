package demo;

import helpers.DateHelper;
import helpers.FormHelper;
import org.openqa.selenium.By;
import org.openqa.selenium.Keys;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.WebDriverWait;

import org.apache.poi.ss.usermodel.*;

import java.time.Duration;
import java.time.LocalDate;
import java.util.ArrayList;
import java.util.List;


import static helpers.WorkflowSupport.*;

public final class MedicalProcedureWorkflowDM {
    public static void addProcedure(WebDriver driver, Sheet procedureSheet, int rowIndex) {
        addProcedure(driver, procedureSheet, rowIndex, false);
    }

    public static void addProcedure(
            WebDriver driver, Sheet procedureSheet, int rowIndex, boolean isTnrWorkflow) {
        int spreadsheetRow = rowIndex + 1;
        String catName = getCellValueAsString(getCell(procedureSheet, rowIndex, 0)).trim();
        String neededOrPerformed = getCellValueAsString(getCell(procedureSheet, rowIndex, 1)).trim();
        LocalDate procedureDate = DateHelper.getCellValueAsDate(getCell(procedureSheet, rowIndex, 2));
        String procedureType = getCellValueAsString(getCell(procedureSheet, rowIndex, 3)).trim();
        String vet = getCellValueAsString(getCell(procedureSheet, rowIndex, 4)).trim();
        String vetClinic = getCellValueAsString(getCell(procedureSheet, rowIndex, 5)).trim();
        String genComments = getCellValueAsString(getCell(procedureSheet, rowIndex, 6));
        String hidComments = getCellValueAsString(getCell(procedureSheet, rowIndex, 7));

        if (!"Needed".equalsIgnoreCase(neededOrPerformed)
                && !"Performed".equalsIgnoreCase(neededOrPerformed)) {
            throw new IllegalArgumentException(
                    "Medical Procedure!B" + spreadsheetRow + " must be either 'Needed' or 'Performed'.");
        }
        if (procedureDate == null) {
            throw new IllegalArgumentException(
                    "Medical Procedure!C" + spreadsheetRow + " must contain a valid date.");
        }
        if (procedureType.isEmpty()) {
            throw new IllegalArgumentException(
                    "Medical Procedure!D" + spreadsheetRow + " must contain a procedure type.");
        }

        openAnimalFromSearch(driver, catName, "Medical Procedure!A" + spreadsheetRow, isTnrWorkflow);
        WebElement addRecordLink = openAnimalHistoryAddForm(
                driver, catName, "Medical History", "med.php", "Add a Medical Procedure");
        WebElement neededRecordLink = "Performed".equalsIgnoreCase(neededOrPerformed)
                ? findDateNeededProcedureLink(driver, procedureType, spreadsheetRow)
                : null;
        boolean updatingNeededRecord = neededRecordLink != null;
        if (updatingNeededRecord) {
            neededRecordLink.click();
            WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
            WebElement neededDateField = wait.until(
                    ExpectedConditions.visibilityOfElementLocated(By.name("nd")));
            neededDateField.clear();
            neededDateField.sendKeys(Keys.TAB);
        } else {
            addRecordLink.click();
        }

        String dateFieldName = "Needed".equalsIgnoreCase(neededOrPerformed) ? "nd" : "gd";
        DateHelper.enterDateText(driver, dateFieldName, procedureDate, true);

        if (!updatingNeededRecord) {
            FormHelper.selectByVisibleText(driver, "tp", procedureType);
        }
        if (!vet.isEmpty()) {
            FormHelper.selectByVisibleText(driver, "v", vet);
        }
        if (!vetClinic.isEmpty()) {
            FormHelper.selectByVisibleText(driver, "vc", vetClinic);
        }
        FormHelper.enterText(driver, "gc", genComments);
        FormHelper.enterText(driver, "hc", hidComments);
        String submitLabel = updatingNeededRecord ? "Update" : "Add";
        By submitButton = By.cssSelector("input#submit[type='submit'][value='" + submitLabel + "']");
        String formUrl = driver.getCurrentUrl();
        driver.findElement(submitButton).click();
        waitForFormSubmission(
                driver, submitButton, formUrl, "Medical Procedure", spreadsheetRow, submitLabel);
    }

    private static WebElement findDateNeededProcedureLink(
            WebDriver driver, String procedureType, int spreadsheetRow) {
        List<WebElement> matchingLinks = new ArrayList<>();
        for (WebElement row : driver.findElements(By.cssSelector("tbody tr"))) {
            List<WebElement> neededDates =
                    row.findElements(By.cssSelector("td[data-label='Date Needed']"));
            if (neededDates.isEmpty() || neededDates.get(0).getText().trim().isEmpty()) {
                continue;
            }

            boolean matchingProcedure = row.findElements(By.cssSelector("td")).stream()
                    .anyMatch(cell -> procedureType.equalsIgnoreCase(cell.getText().trim()));
            if (!matchingProcedure) {
                continue;
            }

            List<WebElement> recordLinks =
                    row.findElements(By.cssSelector("td[data-label='#'] a, td.numeric a"));
            if (recordLinks.size() != 1) {
                throw new IllegalStateException(
                        "Medical Procedure row " + spreadsheetRow + " matched procedure '"
                                + procedureType
                                + "' with a Date Needed date, but did not have exactly one record link.");
            }
            matchingLinks.add(recordLinks.get(0));
        }

        if (matchingLinks.size() > 1) {
            throw new IllegalStateException(
                    "Medical Procedure row " + spreadsheetRow + " found multiple '"
                            + procedureType + "' history entries with Date Needed dates.");
        }
        return matchingLinks.isEmpty() ? null : matchingLinks.get(0);
    }
}
