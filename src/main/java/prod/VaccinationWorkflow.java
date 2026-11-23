package prod;

import helpers.DateHelper;
import helpers.FormHelper;
import helpers.VaccineCodeHelper;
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

final class VaccinationWorkflow {
    static void addVaccinations(WebDriver driver, Sheet vaccSheet, int rowIndex) {
        int spreadsheetRow = rowIndex + 1;
        String catName = getCellValueAsString(getCell(vaccSheet, rowIndex, 0)).trim();
        String neededOrGiven = getCellValueAsString(getCell(vaccSheet, rowIndex, 1)).trim();
        LocalDate vaccDate = DateHelper.getCellValueAsDate(getCell(vaccSheet, rowIndex, 2));
        String vaccType = getCellValueAsString(getCell(vaccSheet, rowIndex, 3)).trim();
        String vet = getCellValueAsString(getCell(vaccSheet, rowIndex, 4));
        String vetClinic = getCellValueAsString(getCell(vaccSheet, rowIndex, 5));
        String genComments = getCellValueAsString(getCell(vaccSheet, rowIndex, 6));
        String hidComments = getCellValueAsString(getCell(vaccSheet, rowIndex, 7));

        if (!"Needed".equalsIgnoreCase(neededOrGiven) && !"Given".equalsIgnoreCase(neededOrGiven)) {
            throw new IllegalArgumentException(
                    "Vaccinations!B" + spreadsheetRow + " must be either 'Needed' or 'Given'.");
        }
        if (vaccDate == null) {
            throw new IllegalArgumentException(
                    "Vaccinations!C" + spreadsheetRow + " must contain a valid date.");
        }

        String vaccineCode = VaccineCodeHelper.getProductionVaccineCode(vaccType);
        if (vaccineCode == null) {
            throw new IllegalArgumentException(
                    "Vaccinations!D" + spreadsheetRow + " contains an unsupported vaccine: '"
                            + vaccType + "'.");
        }

        openAnimalFromSearch(driver, catName, "Vaccinations!A" + spreadsheetRow);
        WebElement addRecordLink = openAnimalHistoryAddForm(
                driver, catName, "Vaccination History", "vaccine.php", "Add a Vaccination Record");
        boolean updatingNeededRecord = "Given".equalsIgnoreCase(neededOrGiven);
        if (updatingNeededRecord) {
            findDateNeededVaccineLink(driver, vaccType, spreadsheetRow).click();
            WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
            wait.until(ExpectedConditions.urlContains("/vp/update.php?id="));
            wait.until(ExpectedConditions.visibilityOfElementLocated(By.name("gd")));
            WebElement neededDateField = wait.until(
                    ExpectedConditions.visibilityOfElementLocated(By.name("nd")));
            neededDateField.clear();
            neededDateField.sendKeys(Keys.TAB);
        } else {
            addRecordLink.click();
        }

        DateHelper.enterDateText(driver, updatingNeededRecord ? "gd" : "nd", vaccDate, true);

        if (!updatingNeededRecord) {
            WebElement vaccineCheckbox = driver.findElement(By.cssSelector(
                    "input[type='checkbox'][name='tv[]'][value='" + vaccineCode + "']"));
            if (!vaccineCheckbox.isSelected()) {
                vaccineCheckbox.click();
            }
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
                driver, submitButton, formUrl, "Vaccinations", spreadsheetRow, submitLabel);
    }

    private static WebElement findDateNeededVaccineLink(
            WebDriver driver, String vaccineType, int spreadsheetRow) {
        By vaccineCells = By.cssSelector("tbody tr td[data-label='Vaccine']");
        new WebDriverWait(driver, Duration.ofSeconds(10))
                .until(ExpectedConditions.presenceOfElementLocated(vaccineCells));

        List<WebElement> matchingLinks = new ArrayList<>();
        for (WebElement row : driver.findElements(By.cssSelector("tbody tr"))) {
            List<WebElement> vaccineLabels =
                    row.findElements(By.cssSelector("td[data-label='Vaccine']"));
            List<WebElement> neededDates =
                    row.findElements(By.cssSelector("td[data-label='Date Needed']"));
            if (vaccineLabels.isEmpty()
                    || neededDates.isEmpty()
                    || !vaccineType.trim().equalsIgnoreCase(vaccineLabels.get(0).getText().trim())
                    || neededDates.get(0).getText().trim().isEmpty()) {
                continue;
            }

            List<WebElement> recordLinks = row.findElements(By.cssSelector("td.numeric a"));
            if (recordLinks.size() != 1) {
                throw new IllegalStateException(
                        "Vaccinations row " + spreadsheetRow + " matched vaccine '" + vaccineType
                                + "' with a Date Needed date, but did not have exactly one record link.");
            }
            matchingLinks.add(recordLinks.get(0));
        }

        if (matchingLinks.isEmpty()) {
            throw new IllegalStateException(
                    "Vaccinations row " + spreadsheetRow + " could not find a '" + vaccineType
                            + "' history entry with a Date Needed date.");
        }
        if (matchingLinks.size() > 1) {
            throw new IllegalStateException(
                    "Vaccinations row " + spreadsheetRow + " found multiple '" + vaccineType
                            + "' history entries with Date Needed dates.");
        }
        return matchingLinks.get(0);
    }
}
