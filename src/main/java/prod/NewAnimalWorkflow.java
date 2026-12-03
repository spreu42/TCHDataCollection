package prod;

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


import static helpers.WorkflowSupport.*;

final class NewAnimalWorkflow {
    static String addNewCat(
            WebDriver driver, Sheet newCatSheet, int rowIndex, boolean isInitialAnimal) {
        // Implementation for adding a new cat based on the data in newCatSheet
        
        //Gather all filled fields for a new cat
        String nameofCat = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(0) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(0)) : "";
        String AliasofCat = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(1) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(1)) : "";
        String breed = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(3) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(3)) : "";
        String catType = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(5) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(5)) : "";
        String readyToAdopt = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(6) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(6)) : "";
        String webDisplay = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(7) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(7)) : "";
        String catStatus = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(8) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(8)) : "";
        LocalDate statusChangeDate = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(9) != null) ? DateHelper.getCellValueAsDate(newCatSheet.getRow(rowIndex).getCell(9)) : null;
        String gender = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(10) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(10)) : "";
        String catColor = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(11) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(11)) : "";
        String chipType = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(12) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(12)) : "";
        String chipNumber = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(13) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(13)) : "";
        String tagNumber = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(14) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(14)) : "";
        String DOBest = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(15) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(15)) : "";
        LocalDate DOB = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(16) != null) ? DateHelper.getCellValueAsDate(newCatSheet.getRow(rowIndex).getCell(16)) :null;
        LocalDate altered = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(17) != null) ? DateHelper.getCellValueAsDate(newCatSheet.getRow(rowIndex).getCell(17)) : null;
        String genComments = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(18) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(18)) : "";
        String hidCommments = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(19) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(19)) : "";
        String distinctFeatures = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(20) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(20)) : "";
        String shortBio = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(21) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(21)) : "";
        String longBio = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(22) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(22)) : "";
        String goodChildrenStat = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(23) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(23)) : "";
        String goodDogStat = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(24) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(24)) : "";
        String noYoungChildrenStat = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(25) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(25)) : "";
        String noDogStat = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(26) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(26)) : "";
        String shyStat = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(27) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(27)) : "";
        String singletonStat = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(28) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(28)) : "";
        String socialStat = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(29) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(29)) : "";
        String unpredictableStat = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(30) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(30)) : "";
        String declawed4PawStat = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(31) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(31)) : "";
        String declawedFrontStat = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(32) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(32)) : "";
        String earTippedStat = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(33) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(33)) : "";
        String FaFFStat = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(34) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(34)) : "";
        String specialNeedsStat = (newCatSheet.getRow(rowIndex) != null && newCatSheet.getRow(rowIndex).getCell(35) != null) ? getCellValueAsString(newCatSheet.getRow(rowIndex).getCell(35)) : "";

        String uniqueCatName = nameofCat;
        if (hasData(newCatSheet, rowIndex)) {
            By addAnimalLink = isInitialAnimal
                    ? By.linkText("Add Animal")
                    : By.cssSelector(
                            "img[src='/i/add.gif'][title='Add Another Animal'][alt='Add Another Animal']");
            String addAnimalLinkDescription = isInitialAnimal
                    ? "Add Animal"
                    : "Add Another Animal";
            try {
                new WebDriverWait(driver, Duration.ofSeconds(15))
                        .until(ExpectedConditions.elementToBeClickable(addAnimalLink))
                        .click();
            } catch (TimeoutException e) {
                throw new IllegalStateException(
                        "Could not find the '" + addAnimalLinkDescription
                                + "' link before adding New Intake - Add row " + (rowIndex + 1)
                                + ". Current page: "
                                + driver.getTitle() + " (" + driver.getCurrentUrl() + ")",
                        e);
            }
            uniqueCatName = CatIncrementer.findAvailableName(driver, nameofCat);
            driver.findElement(By.name("n")).sendKeys(uniqueCatName);
            driver.findElement(By.name("as")).sendKeys(AliasofCat);
            FormHelper.selectOptionalDropdown(driver, "b", breed);
            FormHelper.selectOptionalDropdown(driver, "at", catType);
            if ("Yes".equals(readyToAdopt)) {
                FormHelper.setCheckbox(driver, "rta", true);
            }
            if ("Yes".equals(webDisplay)) {
                FormHelper.setCheckbox(driver, "sw", true);
            }
            FormHelper.selectOptionalDropdown(driver, "st", catStatus);
            String normalizedCatStatus = catStatus.trim();
            if (RulesHelper.shouldEnterStatusChangeDate(normalizedCatStatus)) {
                DateHelper.enterDateText(
                        driver,
                        "std",
                        RulesHelper.statusChangeDate(statusChangeDate, LocalDate.now()),
                        false);
            }
            FormHelper.selectOptionalDropdown(driver, "g", gender);
            FormHelper.selectOptionalDropdown(driver, "pc", catColor);
            FormHelper.selectOptionalDropdown(driver, "mt", chipType);
            driver.findElement(By.name("mn")).sendKeys(chipNumber);
            driver.findElement(By.name("tn")).sendKeys(tagNumber);
            
            if (DOB != null) {
                WebElement dobField = driver.findElement(By.name("bd"));
                DateHelper.selectDateFromPicker(driver, dobField, DOB);
            }

            if (altered != null) {
                DateHelper.enterDateText(driver, "nd", altered, true);
            }

            FormHelper.enterText(driver, "gc", genComments);
            FormHelper.enterText(driver, "hc", hidCommments);
            driver.findElement(By.name("df")).sendKeys(distinctFeatures);
            driver.findElement(By.name("sbio")).sendKeys(shortBio);
            driver.findElement(By.name("lbio")).sendKeys(longBio);
            
            //driver.findElement(By.cssSelector("label[for='e']")).click();

            if ("Yes".equalsIgnoreCase(DOBest.trim())) {
                FormHelper.setCheckbox(driver, "e", true);
                if (!driver.findElement(By.name("e")).isSelected()) {
                    throw new IllegalStateException(
                            "Could not check Estimated Birthday/Age for New Intake - Add row "
                                    + (rowIndex + 1) + ".");
                }
            }

            if ("Yes".equals(goodChildrenStat)) {
                driver.findElement(By.cssSelector("[value='567']")).click();
            }
            if ("Yes".equals(goodDogStat)) {
                driver.findElement(By.cssSelector("[value='570']")).click();
            }
            if ("Yes".equals(noYoungChildrenStat)) {
                driver.findElement(By.cssSelector("[value='618']")).click();
            }
            if ("Yes".equals(noDogStat)) {
                driver.findElement(By.name("1861")).click();
            }
            if ("Yes".equals(shyStat)) {
                driver.findElement(By.name("662")).click();
            }
            if ("Yes".equals(singletonStat)) {
                driver.findElement(By.name("617")).click();
            }
            if ("Yes".equals(socialStat)) {
                driver.findElement(By.name("568")).click();
            }
            if ("Yes".equals(unpredictableStat)) {
                driver.findElement(By.name("664")).click();
            }
            if ("Yes".equals(declawed4PawStat)) {
                driver.findElement(By.name("aa280")).click();
            }
            if ("Yes".equals(declawedFrontStat)) {
                driver.findElement(By.name("aa23")).click();
            }
            if ("Yes".equals(earTippedStat)) {
                driver.findElement(By.name("aa225")).click();
            }
            if ("Yes".equals(FaFFStat)) {
                driver.findElement(By.name("aa1207")).click();
            }
            if ("Yes".equals(specialNeedsStat)) {
                driver.findElement(By.name("aa95")).click();
            }
            //WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
            //wait.until(ExpectedConditions.elementToBeClickable(By.id("justkidding")));
            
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
}
