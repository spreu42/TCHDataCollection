package helpers;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Sheet;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.WebDriverWait;

import java.time.Duration;
import java.time.LocalDate;
import java.util.List;

import static helpers.WorkflowSupport.getCell;
import static helpers.WorkflowSupport.getCellValueAsString;

public final class AddPersonWorkflow {
    private static final int[] PERSON_TYPE_COLUMNS = {
            6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16
    };
    private static final String[] PERSON_TYPE_VALUES = {
            "456", "565", "2554", "1213", "2645", "458", "887", "2636", "730", "459", "1019"
    };
    private static final String[] TEXT_FIELDS = {
            "fn", "mn", "ln", "nn", "an", "county", "hp", "wp", "cp", "e", "e2",
            "a", "a2", "c", "r", "pc", "gc", "hic", "hoc", "bc"
    };
    private static final int[] TEXT_COLUMNS = {
            0, 1, 2, 3, 4, 5, 20, 21, 22, 23, 24,
            25, 26, 27, 28, 29, 32, 33, 34, 35
    };

    private AddPersonWorkflow() {
    }

    public static boolean hasData(Sheet sheet, int rowIndex) {
        return !getCellValueAsString(getCell(sheet, rowIndex, 0)).trim().isEmpty();
    }

    public static void addPerson(WebDriver driver, Sheet sheet, int rowIndex) {
        addPerson(driver, sheet, rowIndex, false);
    }

    public static void addPerson(
            WebDriver driver, Sheet sheet, int rowIndex, boolean isTnrWorkflow) {
        String firstName = value(sheet, rowIndex, 0).trim();
        String lastName = value(sheet, rowIndex, 2).trim();
        if (firstName.isEmpty() || lastName.isEmpty()) {
            throw new IllegalArgumentException(
                    "Add New Person row " + (rowIndex + 1)
                            + " requires both First Name and Last Name.");
        }
        int colonyCaretakerColumn = isTnrWorkflow
                ? WorkflowSupport.getColumnIndexByHeader(sheet, "Colony caretaker")
                : -1;

        WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(15));
        wait.until(ExpectedConditions.elementToBeClickable(By.cssSelector("a[href='/ps/']"))).click();
        wait.until(ExpectedConditions.elementToBeClickable(By.cssSelector("a[href='add.php']"))).click();

        for (int index = 0; index < TEXT_FIELDS.length; index++) {
            String textValue = value(sheet, rowIndex, TEXT_COLUMNS[index]);
            if ("fn".equals(TEXT_FIELDS[index])) {
                textValue = firstName;
            } else if ("ln".equals(TEXT_FIELDS[index])) {
                textValue = lastName;
            }
            FormHelper.enterText(driver, TEXT_FIELDS[index], textValue);
        }

        for (int index = 0; index < PERSON_TYPE_COLUMNS.length; index++) {
            int column = PERSON_TYPE_COLUMNS[index];
            String selected = value(sheet, rowIndex, column).trim();
            if (isTnrWorkflow && column == colonyCaretakerColumn && selected.isEmpty()) {
                selected = "Yes";
            }
            if ("Yes".equalsIgnoreCase(selected)) {
                driver.findElement(By.cssSelector(
                        "input[name='pt[]'][value='" + PERSON_TYPE_VALUES[index] + "']")).click();
            } else if (!selected.isEmpty() && !"No".equalsIgnoreCase(selected)) {
                throw new IllegalArgumentException(
                        "Add New Person row " + (rowIndex + 1) + ", column "
                                + (column + 1)
                                + " must be Yes, No, or blank.");
            }
        }

        FormHelper.selectOptionalDropdown(driver, "g", value(sheet, rowIndex, 17));
        FormHelper.selectOptionalDropdown(driver, "hs", value(sheet, rowIndex, 18));
        FormHelper.selectOptionalDropdown(driver, "hf", value(sheet, rowIndex, 19));
        enterDate(driver, sheet, rowIndex, 30, "Banned");
        enterDate(driver, sheet, rowIndex, 31, "Birthday");

        By submitButton = By.cssSelector(
                "div[id='content'] input[id='submit'][name='submit'][type='submit'][value='Submit']");
        wait.until(ExpectedConditions.elementToBeClickable(submitButton)).click();

        By continueButton = By.cssSelector(
                "div[id='content'] input[id='submit'][name='submit'][type='submit'][value='Continue']");
        WebElement continueElement =
                wait.until(ExpectedConditions.elementToBeClickable(continueButton));
        String continueUrl = driver.getCurrentUrl();
        continueElement.click();
        WorkflowSupport.waitForFormSubmission(
                driver, continueButton, continueUrl, "Add New Person", rowIndex + 1, "Continue");
    }

    public static void recoverToPeoplePage(WebDriver driver, String siteBaseUrl) {
        String peopleUrl = siteBaseUrl.replaceAll("/+$", "") + "/ps/";
        driver.navigate().to(peopleUrl);
        new WebDriverWait(driver, Duration.ofSeconds(10))
                .until(ExpectedConditions.elementToBeClickable(By.cssSelector("a[href='add.php']")));
    }

    public static void returnToAnimalSection(WebDriver driver) {
        WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
        wait.until(ExpectedConditions.elementToBeClickable(By.cssSelector("a[href='/as/']"))).click();
        wait.until(ExpectedConditions.visibilityOfElementLocated(By.id("s")));
    }

    private static void enterDate(
            WebDriver driver, Sheet sheet, int rowIndex, int columnIndex, String label) {
        Cell dateCell = getCell(sheet, rowIndex, columnIndex);
        LocalDate date = DateHelper.getCellValueAsDate(dateCell);
        if (date == null) {
            return;
        }
        List<WebElement> fields = driver.findElements(By.xpath(
                "//tr[.//td[contains(normalize-space(.), '" + label + "')]]//input"));
        if (fields.size() != 1) {
            throw new IllegalStateException(
                    "Could not uniquely locate the " + label + " date field on Add Person/Business.");
        }
        DateHelper.selectDateFromPicker(driver, fields.get(0), date);
    }

    private static String value(Sheet sheet, int rowIndex, int columnIndex) {
        return getCellValueAsString(getCell(sheet, rowIndex, columnIndex));
    }
}
