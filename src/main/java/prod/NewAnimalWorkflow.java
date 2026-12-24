package prod;

import helpers.AddPersonWorkflow;
import helpers.CatIncrementer;
import helpers.DateHelper;
import helpers.FormHelper;
import helpers.RulesHelper;
import org.openqa.selenium.By;
import org.openqa.selenium.TimeoutException;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebDriverException;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.Select;
import org.openqa.selenium.support.ui.WebDriverWait;

import org.apache.poi.ss.usermodel.*;

import java.io.IOException;
import java.nio.file.Path;
import java.time.Duration;
import java.time.LocalDate;
import java.util.List;
import java.util.regex.Pattern;


import static helpers.WorkflowSupport.*;

public final class NewAnimalWorkflow {
    private static final Pattern TNR_TAG_FORMAT = Pattern.compile(
            "^[A-Za-z][A-Za-z.'-]*(?:\\s+[A-Za-z][A-Za-z.'-]*)*\\s+\\d{2}\\s*(?:-\\s*)?\\d+\\s+year\\s+vax$",
            Pattern.CASE_INSENSITIVE);
    public static String addNewCat(
            WebDriver driver, Sheet newCatSheet, int rowIndex, boolean isInitialAnimal) {
        return addNewCat(driver, newCatSheet, rowIndex, isInitialAnimal, false, null);
    }

    public static String addNewCat(
            WebDriver driver,
            Sheet newCatSheet,
            int rowIndex,
            boolean isInitialAnimal,
            boolean isTnrWorkflow) {
        return addNewCat(driver, newCatSheet, rowIndex, isInitialAnimal, isTnrWorkflow, null);
    }

    @SuppressWarnings("null")
    public static String addNewCat(
            WebDriver driver,
            Sheet newCatSheet,
            int rowIndex,
            boolean isInitialAnimal,
            boolean isTnrWorkflow,
            List<String> microchipWarningsOut) {
        // Implementation for adding a new cat based on the data in newCatSheet
        
        //Gather all filled fields for a new cat
        String nameofCat = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(0) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(0)) : "";
        String AliasofCat = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(1) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(1)) : "";
        String breed = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(3) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(3)) : "";
        String catType = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(5) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(5)) : "";
        if (isTnrWorkflow && catType.trim().isEmpty()) {
            catType = "Feral";
        }
        String readyToAdopt = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(6) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(6)) : "";
        String webDisplay = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(7) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(7)) : "";
        String catStatus = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(8) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(8)) : "";
        if (isTnrWorkflow && catStatus.trim().isEmpty()) {
            catStatus = "Released Feral";
        }
        LocalDate statusChangeDate = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(9) != null) ? DateHelper.getCellValueAsDate(newCatSheet.getRow(rowIndex).getCell(9)) : null;
        String gender = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(10) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(10)) : "";
        String catColor = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(11) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(11)) : "";
        String chipType = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(12) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(12)) : "";
        String chipNumber = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(13) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(13)) : "";
        String tagNumber = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(14) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(14)) : "";
        String DOBest = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(15) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(15)) : "";
        DateHelper.TnrAge tnrAge = isTnrWorkflow
                ? DateHelper.parseTnrAge(
                        getNewAnimalCell(newCatSheet, rowIndex, 16, "Year", true),
                        getNewAnimalCell(newCatSheet, rowIndex, 17, "Month", true),
                        getNewAnimalCell(newCatSheet, rowIndex, 18, "Day", true),
                        "New Intake - Add row " + (rowIndex + 1))
                : null;
        LocalDate DOB = isTnrWorkflow
                ? null
                : DateHelper.getCellValueAsDate(getCell(newCatSheet, rowIndex, 16));
        LocalDate altered = DateHelper.getCellValueAsDate(getNewAnimalCell(
                newCatSheet, rowIndex, 17, "Spayed/Neutered Date", isTnrWorkflow));
        String genComments = getNewAnimalField(
                newCatSheet, rowIndex, 18, "General Comments", isTnrWorkflow);
        String hidCommments = getNewAnimalField(
                newCatSheet, rowIndex, 19, "Hidden Comments", isTnrWorkflow);
        String distinctFeatures = getNewAnimalField(
                newCatSheet, rowIndex, 20, "Distinctive Features", isTnrWorkflow);
        String shortBio = getNewAnimalField(
                newCatSheet, rowIndex, 21, "Short Biography", isTnrWorkflow);
        String longBio = getNewAnimalField(
                newCatSheet, rowIndex, 22, "Long Biography", isTnrWorkflow);
        String goodChildrenStat = getNewAnimalField(
                newCatSheet, rowIndex, 23, "Good with children", isTnrWorkflow);
        String goodDogStat = getNewAnimalField(
                newCatSheet, rowIndex, 24, "Good with dogs", isTnrWorkflow);
        String noYoungChildrenStat = getNewAnimalField(
                newCatSheet, rowIndex, 25, "No Young Children", isTnrWorkflow);
        String noDogStat = getNewAnimalField(
                newCatSheet, rowIndex, 26, "Not good with dogs", isTnrWorkflow);
        String shyStat = getNewAnimalField(newCatSheet, rowIndex, 27, "Shy", isTnrWorkflow);
        String singletonStat = getNewAnimalField(
                newCatSheet, rowIndex, 28, "Single Cat Family", isTnrWorkflow);
        String socialStat = getNewAnimalField(newCatSheet, rowIndex, 29, "Social", isTnrWorkflow);
        String unpredictableStat = getNewAnimalField(
                newCatSheet, rowIndex, 30, "Unpredictable - See Other Notes In File", isTnrWorkflow);
        String declawed4PawStat = getNewAnimalField(
                newCatSheet, rowIndex, 31, "Declawed - 4-paw", isTnrWorkflow);
        String declawedFrontStat = getNewAnimalField(
                newCatSheet, rowIndex, 32, "Declawed - front", isTnrWorkflow);
        String earTippedStat = getNewAnimalField(
                newCatSheet, rowIndex, 33, "Ear-tipped", isTnrWorkflow);
        if (isTnrWorkflow && earTippedStat.trim().isEmpty()) {
            earTippedStat = "Yes";
        }
        String FaFFStat = getNewAnimalField(
                newCatSheet, rowIndex, 34, "Foster a Feline Friend", isTnrWorkflow);
        String specialNeedsStat = getNewAnimalField(
                newCatSheet, rowIndex, 35, "Special Needs", isTnrWorkflow);

        String uniqueCatName = nameofCat;
        if (hasData(newCatSheet, rowIndex)) {
            boolean overwriteExisting = isTnrWorkflow
                    && CatIncrementer.openFirstPrefixMatch(driver, "Placeholder");
            if (!overwriteExisting) {
                navigateToAddAnimalForm(driver, isInitialAnimal, rowIndex);
            }
            uniqueCatName = CatIncrementer.findAvailableName(driver, nameofCat);
            setFieldText(driver, "n", uniqueCatName, overwriteExisting);
            setFieldText(driver, "as", AliasofCat, overwriteExisting);
            selectOrResetDropdown(driver, "b", breed, overwriteExisting);
            selectOrResetDropdown(driver, "at", catType, overwriteExisting);
            FormHelper.setCheckbox(driver, "rta", "Yes".equals(readyToAdopt));
            FormHelper.setCheckbox(driver, "sw", "Yes".equals(webDisplay));
            selectOrResetDropdown(driver, "st", catStatus, overwriteExisting);
            String normalizedCatStatus = catStatus.trim();
            if (RulesHelper.shouldEnterStatusChangeDate(normalizedCatStatus)) {
                DateHelper.enterDateText(
                        driver,
                        "std",
                        RulesHelper.statusChangeDate(statusChangeDate, LocalDate.now()),
                        false);
            } else if (overwriteExisting) {
                clearOptionalField(driver, "std");
            }
            selectOrResetDropdown(driver, "g", gender, overwriteExisting);
            selectOrResetDropdown(driver, "pc", catColor, overwriteExisting);
            selectOrResetDropdown(driver, "mt", chipType, overwriteExisting);
            setFieldText(driver, "mn", chipNumber, overwriteExisting);
            if (!chipNumber.trim().isEmpty()
                    && chipNumber.replaceAll("\\D", "").length() < 15
                    && microchipWarningsOut != null) {
                microchipWarningsOut.add("Verify " + uniqueCatName
                        + "'s microchip as the number entered was less than 15 digits");
            }
            setFieldText(driver, "tn", tagNumber, overwriteExisting);
            if (isTnrWorkflow
                    && !tagNumber.trim().isEmpty()
                    && !TNR_TAG_FORMAT.matcher(tagNumber.trim()).matches()
                    && microchipWarningsOut != null) {
                microchipWarningsOut.add("Verify " + uniqueCatName
                        + "'s tag number ('" + tagNumber.trim()
                        + "') as it does not match the expected format (e.g., 'Vondra 26 - 1 year vax')");
            }

            if (isTnrWorkflow) {
                if (overwriteExisting) {
                    clearOptionalField(driver, "bd");
                }
                if (tnrAge != null) {
                    if (!driver.findElements(By.name("year")).isEmpty()) {
                        DateHelper.selectTnrBirthday(driver, tnrAge);
                    } else if (!driver.findElements(By.name("bd")).isEmpty()) {
                        LocalDate derivedDob = LocalDate.now()
                                .minusYears(tnrAge.years())
                                .minusMonths(tnrAge.months())
                                .minusDays(tnrAge.days());
                        DateHelper.selectDateFromPicker(
                                driver, driver.findElement(By.name("bd")), derivedDob);
                    }
                }
            } else if (DOB != null) {
                WebElement dobField = driver.findElement(By.name("bd"));
                DateHelper.selectDateFromPicker(driver, dobField, DOB);
            }

            if (altered != null) {
                DateHelper.enterDateText(driver, "nd", altered, true);
            } else if (overwriteExisting) {
                clearOptionalField(driver, "nd");
            }

            setFieldText(driver, "gc", genComments, overwriteExisting);
            setFieldText(driver, "hc", hidCommments, overwriteExisting);
            setFieldText(driver, "df", distinctFeatures, overwriteExisting);
            setFieldText(driver, "sbio", shortBio, overwriteExisting);
            setFieldText(driver, "lbio", longBio, overwriteExisting);

            if (overwriteExisting) {
                FormHelper.setCheckbox(driver, "e", "Yes".equalsIgnoreCase(DOBest.trim()));
            } else if ("Yes".equalsIgnoreCase(DOBest.trim())) {
                FormHelper.setCheckbox(driver, "e", true);
                if (!driver.findElement(By.name("e")).isSelected()) {
                    throw new IllegalStateException(
                            "Could not check Estimated Birthday/Age for New Intake - Add row "
                                    + (rowIndex + 1) + ".");
                }
            }

            setAttributeCheckbox(driver, By.cssSelector("[value='567']"), "Yes".equals(goodChildrenStat), overwriteExisting);
            setAttributeCheckbox(driver, By.cssSelector("[value='570']"), "Yes".equals(goodDogStat), overwriteExisting);
            setAttributeCheckbox(driver, By.cssSelector("[value='618']"), "Yes".equals(noYoungChildrenStat), overwriteExisting);
            setAttributeCheckbox(driver, By.name("1861"), "Yes".equals(noDogStat), overwriteExisting);
            setAttributeCheckbox(driver, By.name("662"), "Yes".equals(shyStat), overwriteExisting);
            setAttributeCheckbox(driver, By.name("617"), "Yes".equals(singletonStat), overwriteExisting);
            setAttributeCheckbox(driver, By.name("568"), "Yes".equals(socialStat), overwriteExisting);
            setAttributeCheckbox(driver, By.name("664"), "Yes".equals(unpredictableStat), overwriteExisting);
            setAttributeCheckbox(driver, By.name("aa280"), "Yes".equals(declawed4PawStat), overwriteExisting);
            setAttributeCheckbox(driver, By.name("aa23"), "Yes".equals(declawedFrontStat), overwriteExisting);
            setAttributeCheckbox(driver, By.name("aa225"), "Yes".equalsIgnoreCase(earTippedStat.trim()), overwriteExisting);
            setAttributeCheckbox(driver, By.name("aa1207"), "Yes".equals(FaFFStat), overwriteExisting);
            setAttributeCheckbox(driver, By.name("aa95"), "Yes".equals(specialNeedsStat), overwriteExisting);

            By submitButton = By.cssSelector("div[id='content'] input[id='submit']");
            String formUrl = driver.getCurrentUrl();
            driver.findElement(submitButton).click();
            waitForFormSubmission(driver, submitButton, formUrl, "New Intake - Add", rowIndex + 1);
            By similarAnimalsHeading = By.xpath(
                    "//h1[contains(normalize-space(.), 'Similar Animals')]"
                            + " | //h2[contains(normalize-space(.), 'Similar Animals')]");
            boolean similarAnimalsPage = driver.getTitle().contains("Similar Animals")
                    || driver.findElements(similarAnimalsHeading).stream().anyMatch(WebElement::isDisplayed);
            if (similarAnimalsPage) {
                IllegalStateException failure = new IllegalStateException(
                        "New Intake - Add row " + (rowIndex + 1)
                                + " needs review on the Similar Animals page; the spreadsheet row was retained. "
                                + "Current page: " + driver.getTitle() + " (" + driver.getCurrentUrl() + ").");
                try {
                    Path screenshotPath = captureScreenshot(
                            driver, "new-intake-add-row-" + (rowIndex + 1));
                    System.err.println("[Workflow failure] Screenshot saved to: "
                            + screenshotPath.toAbsolutePath());
                } catch (IOException | WebDriverException screenshotFailure) {
                    failure.addSuppressed(screenshotFailure);
                    System.err.println("[Workflow failure] Could not save screenshot: "
                            + screenshotFailure.getMessage());
                }
                throw failure;
            }
        }
        return uniqueCatName;
    }

    private static void navigateToAddAnimalForm(
            WebDriver driver, boolean isInitialAnimal, int rowIndex) {
        By addAnotherLink = By.cssSelector(
                "img[src='/i/add.gif'][title='Add Another Animal'][alt='Add Another Animal']");
        if (!isInitialAnimal && !driver.findElements(addAnotherLink).isEmpty()) {
            new WebDriverWait(driver, Duration.ofSeconds(15))
                    .until(ExpectedConditions.elementToBeClickable(addAnotherLink))
                    .click();
            return;
        }
        if (!isInitialAnimal && driver.findElements(By.linkText("Add Animal")).isEmpty()) {
            AddPersonWorkflow.returnToAnimalSection(driver);
        }
        By addAnimalLink = By.linkText("Add Animal");
        try {
            new WebDriverWait(driver, Duration.ofSeconds(15))
                    .until(ExpectedConditions.elementToBeClickable(addAnimalLink))
                    .click();
        } catch (TimeoutException e) {
            throw new IllegalStateException(
                    "Could not find the 'Add Animal' link before adding New Intake - Add row "
                            + (rowIndex + 1) + ". Current page: "
                            + driver.getTitle() + " (" + driver.getCurrentUrl() + ")",
                    e);
        }
    }

    private static void setFieldText(
            WebDriver driver, String fieldName, String value, boolean clearFirst) {
        WebElement field = driver.findElement(By.name(fieldName));
        if (clearFirst) {
            field.clear();
        }
        if (value != null && !value.isEmpty()) {
            field.sendKeys(value);
        }
    }

    private static void clearOptionalField(WebDriver driver, String fieldName) {
        for (WebElement field : driver.findElements(By.name(fieldName))) {
            field.clear();
        }
    }

    private static void selectOrResetDropdown(
            WebDriver driver, String fieldName, String value, boolean resetWhenBlank) {
        String normalizedValue = value == null ? "" : value.trim();
        if (!normalizedValue.isEmpty()) {
            FormHelper.selectByVisibleText(driver, fieldName, normalizedValue);
        } else if (resetWhenBlank) {
            Select select = new Select(driver.findElement(By.name(fieldName)));
            if (!select.getOptions().isEmpty()) {
                select.selectByIndex(0);
            }
        }
    }

    private static void setAttributeCheckbox(
            WebDriver driver, By locator, boolean selected, boolean resetWhenFalse) {
        if (!selected && !resetWhenFalse) {
            return;
        }
        WebElement checkbox = driver.findElement(locator);
        if (checkbox.isSelected() != selected) {
            checkbox.click();
        }
    }

    private static String getNewAnimalField(
            Sheet sheet, int rowIndex, int defaultColumn, String header, boolean isTnrWorkflow) {
        return getCellValueAsString(getNewAnimalCell(
                sheet, rowIndex, defaultColumn, header, isTnrWorkflow));
    }

    private static Cell getNewAnimalCell(
            Sheet sheet, int rowIndex, int defaultColumn, String header, boolean isTnrWorkflow) {
        int columnIndex = isTnrWorkflow
                ? getColumnIndexByHeader(sheet, header)
                : defaultColumn;
        return getCell(sheet, rowIndex, columnIndex);
    }
}
