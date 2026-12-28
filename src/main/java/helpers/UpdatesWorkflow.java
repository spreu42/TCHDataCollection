package helpers;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.Select;
import org.openqa.selenium.support.ui.WebDriverWait;

import java.time.Duration;
import java.time.LocalDate;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

public final class UpdatesWorkflow {
    private static final int CURRENT_NAME_COLUMN = 0;
    private static final int NEW_NAME_COLUMN = 1;
    private static final int BREED_COLUMN = 2;
    private static final int STATUS_COLUMN = 3;
    private static final int GENDER_COLUMN = 4;
    private static final int COLOR_COLUMN = 5;
    private static final int STATUS_DATE_COLUMN = 6;
    private static final int READY_TO_ADOPT_COLUMN = 7;
    private static final int DISPLAY_ON_WEB_COLUMN = 8;
    private static final int DISTINCTIVE_FEATURES_COLUMN = 9;
    private static final int GENERAL_COMMENTS_COLUMN = 10;
    private static final int HIDDEN_COMMENTS_COLUMN = 11;
    private static final int CHANGE_PRESCRIPTION_COLUMN = 12;
    private static final int END_PRESCRIPTION_COLUMN = 13;
    private static final int PRESCRIPTION_CHANGE_DATE_COLUMN = 14;
    private static final String ALIAS_SEPARATOR = "; ";

    private UpdatesWorkflow() {
    }

    public static boolean hasData(Sheet sheet, int rowIndex) {
        Row row = sheet.getRow(rowIndex);
        if (row == null) {
            return false;
        }
        for (int columnIndex = CURRENT_NAME_COLUMN;
                columnIndex <= PRESCRIPTION_CHANGE_DATE_COLUMN;
                columnIndex++) {
            if (!WorkflowSupport.getCellValueAsString(
                    row.getCell(columnIndex)).trim().isEmpty()) {
                return true;
            }
        }
        return false;
    }

    public static void updateExistingCat(
            WebDriver driver, Sheet updatesSheet, int rowIndex, Workbook workbook) {
        String sourceCell = "Updates row " + (rowIndex + 1);
        String currentName = getValue(updatesSheet, rowIndex, CURRENT_NAME_COLUMN).trim();
        if (currentName.isEmpty()) {
            throw new IllegalArgumentException(
                    sourceCell + " must include a Current Name to identify the cat.");
        }
        if (!hasUpdateValue(updatesSheet, rowIndex)) {
            throw new IllegalArgumentException(
                    sourceCell + " has no update values; enter at least one field to change.");
        }

        WorkflowSupport.openAnimalFromSearch(driver, currentName, sourceCell);
        WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
        WebElement nameField = wait.until(
                ExpectedConditions.visibilityOfElementLocated(By.name("n")));
        String profileName = valueOf(nameField).trim();
        if (!currentName.equalsIgnoreCase(profileName)) {
            throw new IllegalStateException(
                    sourceCell + " searched for '" + currentName
                            + "', but the opened profile contains the name '" + profileName + "'.");
        }

        String assignedName = profileName;
        if (hasProfileUpdateValue(updatesSheet, rowIndex)) {
            String requestedName = getValue(updatesSheet, rowIndex, NEW_NAME_COLUMN).trim();
            if (!requestedName.isEmpty()) {
                assignedName = requestedName.equalsIgnoreCase(profileName)
                        ? requestedName
                        : CatIncrementer.findAvailableName(driver, requestedName);
                if (!assignedName.equals(profileName)) {
                    WebElement aliasesField = driver.findElement(By.name("as"));
                    if (!requestedName.equalsIgnoreCase(profileName)) {
                        String existingAliases = valueOf(aliasesField);
                        aliasesField.clear();
                        aliasesField.sendKeys(appendAlias(
                                existingAliases, profileName));
                    }
                    nameField.clear();
                    nameField.sendKeys(assignedName);
                    if (!assignedName.equals(valueOf(nameField))) {
                        throw new IllegalStateException(
                                "Could not enter the assigned name '" + assignedName
                                        + "' on " + sourceCell + ".");
                    }
                }
            }

            selectOptionalValue(driver, "b", getValue(updatesSheet, rowIndex, BREED_COLUMN));
            setOptionalCheckbox(
                    driver, "rta", getValue(updatesSheet, rowIndex, READY_TO_ADOPT_COLUMN), sourceCell);
            setOptionalCheckbox(
                    driver, "sw", getValue(updatesSheet, rowIndex, DISPLAY_ON_WEB_COLUMN), sourceCell);

            String status = getValue(updatesSheet, rowIndex, STATUS_COLUMN).trim();
            if (!status.isEmpty()) {
                FormHelper.selectOptionalDropdown(driver, "st", status);
            }
            LocalDate overrideDate = status.isEmpty()
                    || RulesHelper.shouldEnterStatusChangeDate(status)
                    ? getDateValue(updatesSheet, rowIndex, STATUS_DATE_COLUMN)
                    : null;
            String statusForDate = status.isEmpty()
                    ? new Select(driver.findElement(By.name("st")))
                            .getFirstSelectedOption().getText().trim()
                    : status;
            if (RulesHelper.shouldEnterStatusChangeDate(statusForDate)
                    && (!status.isEmpty() || overrideDate != null)) {
                LocalDate dateToEnter = status.isEmpty()
                        ? overrideDate
                        : RulesHelper.statusChangeDate(overrideDate, LocalDate.now());
                DateHelper.enterDateText(driver, "std", dateToEnter, false);
            }

            selectOptionalValue(driver, "g", getValue(updatesSheet, rowIndex, GENDER_COLUMN));
            selectOptionalValue(driver, "pc", getValue(updatesSheet, rowIndex, COLOR_COLUMN));
            setOptionalFieldText(driver, "df", getValue(updatesSheet, rowIndex, DISTINCTIVE_FEATURES_COLUMN));
            setOptionalFieldText(driver, "gc", getValue(updatesSheet, rowIndex, GENERAL_COMMENTS_COLUMN));
            setOptionalFieldText(driver, "hc", getValue(updatesSheet, rowIndex, HIDDEN_COMMENTS_COLUMN));

            WebElement profileForm = findProfileForm(nameField, sourceCell);
            WebElement submitButton = findProfileSubmitButton(profileForm, sourceCell);
            String formUrl = driver.getCurrentUrl();
            new WebDriverWait(driver, Duration.ofSeconds(10))
                    .until(ExpectedConditions.elementToBeClickable(submitButton))
                    .click();
            WorkflowSupport.waitForFormSubmission(
                    driver, submitButton, formUrl, "Updates", rowIndex + 1, "Submit");

            Map<String, String> nameReplacements = new LinkedHashMap<>();
            if (!profileName.equalsIgnoreCase(assignedName)) {
                nameReplacements.put(profileName, assignedName);
            }
            if (!requestedName.isEmpty() && !requestedName.equalsIgnoreCase(assignedName)) {
                nameReplacements.put(requestedName, assignedName);
            }
            if (!nameReplacements.isEmpty()) {
                AnimalNameHelper.replaceExistingAnimalNameAssignments(
                        workbook, nameReplacements);
            }
        }

        String changePrescription = getValue(updatesSheet, rowIndex, CHANGE_PRESCRIPTION_COLUMN).trim();
        String endPrescription = getValue(updatesSheet, rowIndex, END_PRESCRIPTION_COLUMN).trim();
        LocalDate prescriptionChangeDate = getDateValue(
                updatesSheet, rowIndex, PRESCRIPTION_CHANGE_DATE_COLUMN);
        LocalDate effectiveChangeDate = prescriptionChangeDate != null
                ? prescriptionChangeDate
                : LocalDate.now();
        if (!changePrescription.isEmpty()) {
            endActivePrescription(driver, assignedName, changePrescription,
                    effectiveChangeDate, sourceCell);
        }
        if (!endPrescription.isEmpty()) {
            endActivePrescription(driver, assignedName, endPrescription,
                    effectiveChangeDate, sourceCell);
        }
    }

    private static void endActivePrescription(
            WebDriver driver,
            String catName,
            String medicationName,
            LocalDate endDate,
            String sourceCell) {
        WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
        if (!driver.getCurrentUrl().contains("medication.php?id=")) {
            Select history = new Select(wait.until(
                    ExpectedConditions.elementToBeClickable(By.cssSelector("select.history"))));
            history.selectByVisibleText("Medication Prescriptions");
            wait.until(ExpectedConditions.urlContains("medication.php?id="));
        }
        wait.until(ExpectedConditions.presenceOfElementLocated(By.cssSelector("table.sortable")));

        WebElement targetLink = findPrescriptionUpdateLink(driver, medicationName);
        if (targetLink == null) {
            throw new IllegalStateException(
                    sourceCell + ": could not find an active recurring prescription (with a Start Date and no End Date) for '"
                            + medicationName + "' on '" + catName + "'.");
        }
        targetLink.click();
        wait.until(ExpectedConditions.urlContains("/mep/update.php?id="));
        wait.until(ExpectedConditions.visibilityOfElementLocated(By.name("tbed")));

        // tbed does not use the standard date picker; enter mm/dd/yyyy text directly.
        DateHelper.enterDateText(driver, "tbed", endDate, false, false);

        WebElement submitButton = wait.until(ExpectedConditions.elementToBeClickable(
                By.cssSelector("input#submit[type='submit'][name='submit'][value='Update']")));
        String formUrl = driver.getCurrentUrl();
        submitButton.click();
        WorkflowSupport.waitForFormSubmission(
                driver, submitButton, formUrl, "Updates", 0, "Update");
    }

    private static WebElement findPrescriptionUpdateLink(WebDriver driver, String medicationName) {
        String normalizedTarget = medicationName.trim().toLowerCase();
        for (WebElement row : driver.findElements(By.cssSelector("table.sortable tbody tr"))) {
            List<WebElement> medCells = row.findElements(By.cssSelector("td[data-label='Medication']"));
            if (medCells.isEmpty()) {
                continue;
            }
            String medText = medCells.get(0).getText().trim().toLowerCase();
            if (!medText.equals(normalizedTarget) && !medText.contains(normalizedTarget)) {
                continue;
            }

            List<WebElement> startCells = row.findElements(By.cssSelector("td[data-label='Start Date']"));
            List<WebElement> endCells = row.findElements(By.cssSelector("td[data-label='End Date']"));
            boolean hasStartDate = !startCells.isEmpty() && !startCells.get(0).getText().trim().isEmpty();
            boolean hasEndDate = !endCells.isEmpty() && !endCells.get(0).getText().trim().isEmpty();
            if (!hasStartDate || hasEndDate) {
                continue;
            }

            List<WebElement> numberLinks = row.findElements(
                    By.cssSelector("td[data-label='#'] a[href*='/mep/update.php?id=']"));
            if (!numberLinks.isEmpty()) {
                return numberLinks.get(0);
            }
        }
        return null;
    }

    private static boolean hasProfileUpdateValue(Sheet sheet, int rowIndex) {
        for (int columnIndex = NEW_NAME_COLUMN;
                columnIndex <= HIDDEN_COMMENTS_COLUMN;
                columnIndex++) {
            if (!getValue(sheet, rowIndex, columnIndex).trim().isEmpty()) {
                return true;
            }
        }
        return false;
    }

    private static boolean hasUpdateValue(Sheet sheet, int rowIndex) {
        for (int columnIndex = NEW_NAME_COLUMN;
                columnIndex <= PRESCRIPTION_CHANGE_DATE_COLUMN;
                columnIndex++) {
            if (!getValue(sheet, rowIndex, columnIndex).trim().isEmpty()) {
                return true;
            }
        }
        return false;
    }

    private static WebElement findProfileForm(WebElement nameField, String sourceCell) {
        List<WebElement> forms = nameField.findElements(By.xpath("./ancestor::form[1]"));
        if (forms.size() != 1) {
            throw new IllegalStateException(
                    sourceCell + " could not identify the profile form containing the animal name.");
        }
        return forms.get(0);
    }

    private static WebElement findProfileSubmitButton(WebElement profileForm, String sourceCell) {
        List<WebElement> submitButtons = profileForm.findElements(By.cssSelector(
                "input[type='submit'][name='submit'][value='Submit']"));
        if (submitButtons.size() != 1) {
            throw new IllegalStateException(
                    sourceCell + " expected one Submit button in the profile form, but found "
                            + submitButtons.size() + ".");
        }
        return submitButtons.get(0);
    }

    private static String getValue(Sheet sheet, int rowIndex, int columnIndex) {
        return WorkflowSupport.getCellValueAsString(
                WorkflowSupport.getCell(sheet, rowIndex, columnIndex));
    }

    private static LocalDate getDateValue(Sheet sheet, int rowIndex, int columnIndex) {
        Cell cell = WorkflowSupport.getCell(sheet, rowIndex, columnIndex);
        if (cell == null || WorkflowSupport.getCellValueAsString(cell).trim().isEmpty()) {
            return null;
        }
        LocalDate date = DateHelper.getCellValueAsDate(cell);
        if (date == null) {
            throw new IllegalArgumentException(
                    "Updates row " + (rowIndex + 1)
                            + " has a Status Change Date that is not an Excel date.");
        }
        return date;
    }

    private static String valueOf(WebElement element) {
        String value = element.getDomProperty("value");
        return value == null ? "" : value;
    }

    private static String appendAlias(String existingAliases, String currentName) {
        String normalizedAliases = existingAliases == null ? "" : existingAliases.trim();
        for (String alias : normalizedAliases.split(";")) {
            if (currentName.equalsIgnoreCase(alias.trim())) {
                return normalizedAliases;
            }
        }
        return normalizedAliases.isEmpty()
                ? currentName
                : normalizedAliases + ALIAS_SEPARATOR + currentName;
    }

    private static void selectOptionalValue(WebDriver driver, String fieldName, String value) {
        FormHelper.selectOptionalDropdown(driver, fieldName, value);
    }

    private static void setOptionalFieldText(WebDriver driver, String fieldName, String value) {
        if (value == null || value.trim().isEmpty()) {
            return;
        }
        WebElement field = driver.findElement(By.name(fieldName));
        field.clear();
        field.sendKeys(value);
    }

    private static void setOptionalCheckbox(
            WebDriver driver, String fieldName, String value, String sourceCell) {
        String normalizedValue = value == null ? "" : value.trim();
        if (normalizedValue.isEmpty()) {
            return;
        }
        if (!"Yes".equalsIgnoreCase(normalizedValue)
                && !"No".equalsIgnoreCase(normalizedValue)) {
            throw new IllegalArgumentException(
                    sourceCell + " field '" + fieldName
                            + "' must be Yes, No, or blank, but was '" + value + "'.");
        }
        FormHelper.setCheckbox(driver, fieldName, "Yes".equalsIgnoreCase(normalizedValue));
    }
}
