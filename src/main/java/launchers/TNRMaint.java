package launchers;

import helpers.WorkflowSupport;
import helpers.AddPersonSheetHelper;
import helpers.AddPersonWorkflow;
import helpers.AnimalNameHelper;
import helpers.DateHelper;
import helpers.NewAnimalRuleHelper;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.WebDriverWait;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.File;
import java.io.FileInputStream;
import java.io.IOException;
import java.time.Duration;
import java.time.LocalDate;
import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

import helpers.SpreadsheetRowHelper;
import prod.CheckInWorkflow;
import prod.ColonyWorkflow;
import prod.MedicalCheckUpWorkflow;
import prod.MedicalProcedureWorkflow;
import prod.NewAnimalWorkflow;
import prod.PrescriptionWorkflow;
import prod.ReleaseWorkflow;
import prod.VaccinationWorkflow;


public class TNRMaint {
    public static void main(String[] args) throws IOException {
        run(new File("src/main/resources/TNRWorkbook.xlsx"));
    }

    @SuppressWarnings("null")
    public static void run(File workbookFile) throws IOException {
        String username = WorkflowSupport.requireEnvironmentVariable("USER_PROD");
        String password = WorkflowSupport.requireEnvironmentVariable("PASS_PROD");
        SpreadsheetRowHelper.ensureWorkbookClosed(workbookFile);
        Workbook loadedWorkbook;
        try (FileInputStream input = new FileInputStream(workbookFile)) {
            loadedWorkbook = new XSSFWorkbook(input);
        }
        try (Workbook workbook = loadedWorkbook) {
            Sheet newCatSheet = workbook.getSheet("New Intake - Add");
            Sheet checkinSheet = workbook.getSheet("New Intake - Check-In");
            Sheet vaccSheet = workbook.getSheet("Vaccinations");
            Sheet medCheckSheet = workbook.getSheet("Medical Check-Up");
            Sheet procedureSheet = workbook.getSheet("Medical Procedure");
            Sheet prescriptionSheet = workbook.getSheet("Prescriptions");
            Sheet addPersonSheet = AddPersonSheetHelper.findSheet(workbook);
            Sheet colonySheet = ColonyWorkflow.findAddColonySheet(workbook);
            Sheet releaseSheet = ReleaseWorkflow.requireReleaseInfoSheet(workbook);

            AnimalNameHelper.validateUniqueNewAnimalNames(newCatSheet);

            List<String> microchipWarnings = new ArrayList<>();
            WebDriver driver = new ChromeDriver();
            try {
                driver.get("https://ishelter.ishelters.com/");

                WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
                wait.until(ExpectedConditions.presenceOfElementLocated(By.id("email")));
                driver.findElement(By.id("email")).sendKeys(username);
                driver.findElement(By.id("password")).sendKeys(password);
                driver.findElement(By.id("submit")).click();
                wait.until(ExpectedConditions.elementToBeClickable(
                        By.cssSelector("a[href='/as/']"))).click();
                Runnable rowFailureRecovery = () -> WorkflowSupport.recoverAfterWorkflowFailure(
                        driver, "https://ishelter.ishelters.com/as/");

                if (addPersonSheet != null) {
                    SpreadsheetRowHelper.processRows(
                            addPersonSheet,
                            workbook,
                            workbookFile,
                            rowIndex -> AddPersonWorkflow.hasData(addPersonSheet, rowIndex),
                            rowIndex -> AddPersonWorkflow.addPerson(
                                    driver, addPersonSheet, rowIndex, true),
                            () -> AddPersonWorkflow.recoverToPeoplePage(
                                    driver, "https://ishelter.ishelters.com"));
                    AddPersonWorkflow.returnToAnimalSection(driver);
                }

                if (colonySheet != null) {
                    SpreadsheetRowHelper.processRows(
                            colonySheet,
                            workbook,
                            workbookFile,
                            rowIndex -> ColonyWorkflow.hasData(colonySheet, rowIndex),
                            rowIndex -> ColonyWorkflow.addColony(
                                    driver, colonySheet, rowIndex, workbook, releaseSheet),
                            rowFailureRecovery,
                            rowIndex -> ColonyWorkflow.hasWorkflowNote(colonySheet, rowIndex));
                    AddPersonWorkflow.returnToAnimalSection(driver);
                }

                List<String> addedAnimalNames = new ArrayList<>();
                Map<String, LocalDate> addedAnimalBirthDates = new LinkedHashMap<>();
                Map<String, String> requestedToAssignedNames = new LinkedHashMap<>();
                int countedNewAnimalRows = 0;
                for (int rowIndex = 1; rowIndex <= newCatSheet.getLastRowNum(); rowIndex++) {
                    if (WorkflowSupport.hasData(newCatSheet, rowIndex)) {
                        countedNewAnimalRows++;
                    }
                }
                final int totalNewAnimalRows = countedNewAnimalRows;
                int[] remainingNewAnimalRows = { totalNewAnimalRows };
                SpreadsheetRowHelper.processRows(
                        newCatSheet,
                        workbook,
                        workbookFile,
                        rowIndex -> WorkflowSupport.hasData(newCatSheet, rowIndex),
                        rowIndex -> {
                            String animalName = WorkflowSupport
                                    .getCellValueAsString(WorkflowSupport.getCell(newCatSheet, rowIndex, 0))
                                    .trim();
                            DateHelper.TnrAge tnrAge = DateHelper.parseTnrAge(
                                    WorkflowSupport.getCell(
                                            newCatSheet,
                                            rowIndex,
                                            WorkflowSupport.getColumnIndexByHeader(newCatSheet, "Year")),
                                    WorkflowSupport.getCell(
                                            newCatSheet,
                                            rowIndex,
                                            WorkflowSupport.getColumnIndexByHeader(newCatSheet, "Month")),
                                    WorkflowSupport.getCell(
                                            newCatSheet,
                                            rowIndex,
                                            WorkflowSupport.getColumnIndexByHeader(newCatSheet, "Day")),
                                    "New Intake - Add row " + (rowIndex + 1));
                            LocalDate dateOfBirth = tnrAge == null
                                    ? null
                                    : tnrAge.toApproximateBirthDate(LocalDate.now());
                            String assignedName = NewAnimalWorkflow.addNewCat(
                                    driver,
                                    newCatSheet,
                                    rowIndex,
                                    remainingNewAnimalRows[0] == totalNewAnimalRows,
                                    true,
                                    microchipWarnings);
                            requestedToAssignedNames.put(animalName, assignedName);
                            addedAnimalNames.add(assignedName);
                            addedAnimalBirthDates.put(assignedName, dateOfBirth);
                            remainingNewAnimalRows[0]--;
                        },
                        rowFailureRecovery);

                if (AnimalNameHelper.replaceAnimalNameAssignments(workbook, requestedToAssignedNames)) {
                    SpreadsheetRowHelper.saveWorkbookNow(workbook, workbookFile);
                }

                String newlyAddedAnimalName = addedAnimalNames.size() == 1
                        ? addedAnimalNames.get(0)
                        : null;
                LocalDate collectionDate = LocalDate.now();
                NewAnimalRuleHelper.addNeededRows(
                        checkinSheet,
                        procedureSheet,
                        vaccSheet,
                        addedAnimalBirthDates,
                        workbook,
                        workbookFile,
                        collectionDate,
                        true);
                ReleaseWorkflow.prepareReleaseDates(
                        releaseSheet, checkinSheet, workbook, workbookFile);
                for (int rowIndex = 1; rowIndex <= checkinSheet.getLastRowNum(); rowIndex++) {
                    if (WorkflowSupport.hasData(checkinSheet, rowIndex)
                            && !WorkflowSupport.hasCheckInCatNames(checkinSheet, rowIndex)) {
                        System.err.println("Skipping check-in row " + (rowIndex + 1)
                                + ": the cat count is filled, but the cat-name list is blank.");
                    }
                }
                String[] directCheckInAnimalName = { newlyAddedAnimalName };
                boolean[] checkInFailed = { false };
                SpreadsheetRowHelper.processRows(
                        checkinSheet,
                        workbook,
                        workbookFile,
                        rowIndex -> WorkflowSupport.hasCheckInCatNames(checkinSheet, rowIndex),
                        rowIndex -> {
                            CheckInWorkflow.createCheckInRecord(
                                    driver, checkinSheet, rowIndex, directCheckInAnimalName[0], true);
                            directCheckInAnimalName[0] = null;
                        },
                        () -> {
                            directCheckInAnimalName[0] = null;
                            checkInFailed[0] = true;
                            rowFailureRecovery.run();
                        });
                if (checkInFailed[0]) {
                    throw new IllegalStateException(
                            "New Intake - Check-In failed; halting all remaining TNR steps "
                                    + "(Release Info, medical, vaccinations, and prescriptions).");
                }
                for (int rowIndex = 1; rowIndex <= releaseSheet.getLastRowNum(); rowIndex++) {
                    if (WorkflowSupport.hasData(releaseSheet, rowIndex)
                            && !ReleaseWorkflow.hasCatNames(releaseSheet, rowIndex)) {
                        System.err.println("Skipping Release Info row " + (rowIndex + 1)
                                + ": the cat count is filled, but the cat-name list is blank.");
                    }
                }
                SpreadsheetRowHelper.processRows(
                        releaseSheet,
                        workbook,
                        workbookFile,
                        rowIndex -> ReleaseWorkflow.hasCatNames(releaseSheet, rowIndex),
                        rowIndex -> ReleaseWorkflow.createReleaseRecord(
                                driver, releaseSheet, rowIndex),
                        rowFailureRecovery);
                SpreadsheetRowHelper.processRows(
                        procedureSheet,
                        workbook,
                        workbookFile,
                        rowIndex -> WorkflowSupport.hasMedicalRecordData(
                                procedureSheet, "Medical Procedure", rowIndex),
                        rowIndex -> MedicalProcedureWorkflow.addProcedure(
                                driver, procedureSheet, rowIndex, true),
                        rowFailureRecovery);
                SpreadsheetRowHelper.processRows(
                        medCheckSheet,
                        workbook,
                        workbookFile,
                        rowIndex -> WorkflowSupport.hasMedicalRecordData(
                                medCheckSheet, "Medical Check-Up", rowIndex),
                        rowIndex -> MedicalCheckUpWorkflow.addMedCheck(
                                driver, medCheckSheet, rowIndex, true),
                        rowFailureRecovery);
                SpreadsheetRowHelper.processRows(
                        vaccSheet,
                        workbook,
                        workbookFile,
                        rowIndex -> WorkflowSupport.hasMedicalRecordData(
                                vaccSheet, "Vaccinations", rowIndex),
                        rowIndex -> VaccinationWorkflow.addVaccinations(
                                driver, vaccSheet, rowIndex, true),
                        rowFailureRecovery);
                PrescriptionWorkflow.Context prescriptionContext = new PrescriptionWorkflow.Context();
                SpreadsheetRowHelper.processRows(
                        prescriptionSheet,
                        workbook,
                        workbookFile,
                        rowIndex -> WorkflowSupport.hasPrescriptionData(prescriptionSheet, rowIndex),
                        rowIndex -> prescriptionContext.addPrescription(
                                driver, prescriptionSheet, rowIndex, true),
                        () -> {
                            prescriptionContext.resetAfterFailure();
                            rowFailureRecovery.run();
                        });
            } finally {
                for (String warning : microchipWarnings) {
                    System.out.println("[Warning] " + warning);
                }
                driver.quit();
            }
        }
    }
}
