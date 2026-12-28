package launchers;

import helpers.WorkflowSupport;
import helpers.AddPersonSheetHelper;
import helpers.AddPersonWorkflow;
import helpers.AnimalNameHelper;
import helpers.DateHelper;
import helpers.DiagnosticRuleHelper;
import helpers.UpdatesSheetHelper;
import helpers.UpdatesWorkflow;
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

import helpers.MoveSheetHelper;
import helpers.SpreadsheetRowHelper;
import prod.MoveWorkflow;
import demo.CheckInWorkflowDM;
import demo.DiagnosticsWorkflowDM;
import demo.MedicalCheckUpWorkflowDM;
import demo.MedicalProcedureWorkflowDM;
import demo.NewAnimalWorkflowDM;
import demo.PrescriptionWorkflowDM;
import demo.VaccinationWorkflowDM;


public class StandardShelterMaintDM {
    public static void main(String[] args) throws IOException {
        String username = WorkflowSupport.requireEnvironmentVariable("TCH_USER");
        String password = WorkflowSupport.requireEnvironmentVariable("TCH_PASSWORD");
        File workbookFile = new File("src/main/resources/DCWorkbookDM.xlsx");
        SpreadsheetRowHelper.ensureWorkbookClosed(workbookFile);
        Workbook loadedWorkbook;
        try (FileInputStream input = new FileInputStream(workbookFile)) {
            loadedWorkbook = new XSSFWorkbook(input);
        }
        try (Workbook workbook = loadedWorkbook) {
            Sheet newCatSheet = workbook.getSheet("New Intake - Add");
            Sheet checkinSheet = workbook.getSheet("New Intake - Check-In");
            Sheet vaccSheet = workbook.getSheet("Vaccinations");
            Sheet diagSheet = workbook.getSheet("Diagnostics");
            Sheet medCheckSheet = workbook.getSheet("Medical Check-Up");
            Sheet procedureSheet = workbook.getSheet("Medical Procedure");
            Sheet prescriptionSheet = workbook.getSheet("Prescriptions");
            Sheet addPersonSheet = AddPersonSheetHelper.findSheet(workbook);
            Sheet updatesSheet = UpdatesSheetHelper.requireUpdatesSheet(workbook);
            Sheet movesSheet = MoveSheetHelper.findMovesSheet(workbook);

            AnimalNameHelper.validateUniqueNewAnimalNames(newCatSheet);

            WebDriver driver = new ChromeDriver();
            try {
                // Demo/test site.
                driver.get("https://ishelter.demoshelters.com/login.php");

                WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
                wait.until(ExpectedConditions.presenceOfElementLocated(By.id("email")));
                driver.findElement(By.id("email")).sendKeys(username);
                driver.findElement(By.id("password")).sendKeys(password);
                driver.findElement(By.id("submit")).click();
                wait.until(ExpectedConditions.elementToBeClickable(
                        By.cssSelector("a[href='/as/']"))).click();
                Runnable rowFailureRecovery = () -> WorkflowSupport.recoverAfterWorkflowFailure(
                        driver, "https://ishelter.demoshelters.com/as/");

                if (addPersonSheet != null) {
                    SpreadsheetRowHelper.processRows(
                            addPersonSheet,
                            workbook,
                            workbookFile,
                            rowIndex -> AddPersonWorkflow.hasData(addPersonSheet, rowIndex),
                            rowIndex -> AddPersonWorkflow.addPerson(driver, addPersonSheet, rowIndex),
                            () -> AddPersonWorkflow.recoverToPeoplePage(
                                    driver, "https://ishelter.demoshelters.com"));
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
                            LocalDate dateOfBirth = DateHelper.getCellValueAsDate(
                                    WorkflowSupport.getCell(newCatSheet, rowIndex, 16));
                            String assignedName = NewAnimalWorkflowDM.addNewCat(
                                    driver,
                                    newCatSheet,
                                    rowIndex,
                                    remainingNewAnimalRows[0] == totalNewAnimalRows);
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
                DiagnosticRuleHelper.addComboNeededRows(
                        checkinSheet,
                        diagSheet,
                        addedAnimalBirthDates,
                        workbook,
                        workbookFile,
                        LocalDate.now());
                for (int rowIndex = 1; rowIndex <= checkinSheet.getLastRowNum(); rowIndex++) {
                    if (WorkflowSupport.hasData(checkinSheet, rowIndex)
                            && !WorkflowSupport.hasCheckInCatNames(checkinSheet, rowIndex)) {
                        System.err.println("Skipping check-in row " + (rowIndex + 1)
                                + ": the cat count is filled, but the cat-name list is blank.");
                    }
                }
                String[] directCheckInAnimalName = { newlyAddedAnimalName };
                SpreadsheetRowHelper.processRows(
                        checkinSheet,
                        workbook,
                        workbookFile,
                        rowIndex -> WorkflowSupport.hasCheckInCatNames(checkinSheet, rowIndex),
                        rowIndex -> {
                            CheckInWorkflowDM.createCheckInRecord(
                                    driver, checkinSheet, rowIndex, directCheckInAnimalName[0]);
                            directCheckInAnimalName[0] = null;
                        },
                        () -> {
                            directCheckInAnimalName[0] = null;
                            rowFailureRecovery.run();
                        });
                SpreadsheetRowHelper.processRows(
                        updatesSheet,
                        workbook,
                        workbookFile,
                        rowIndex -> UpdatesWorkflow.hasData(updatesSheet, rowIndex),
                        rowIndex -> UpdatesWorkflow.updateExistingCat(
                                driver, updatesSheet, rowIndex, workbook),
                        rowFailureRecovery);
                if (movesSheet != null) {
                    SpreadsheetRowHelper.processRows(
                            movesSheet,
                            workbook,
                            workbookFile,
                            rowIndex -> MoveWorkflow.hasData(movesSheet, rowIndex),
                            rowIndex -> MoveWorkflow.moveExistingCat(driver, movesSheet, rowIndex),
                            rowFailureRecovery);
                }
                SpreadsheetRowHelper.processRows(
                        procedureSheet,
                        workbook,
                        workbookFile,
                        rowIndex -> WorkflowSupport.hasMedicalRecordData(
                                procedureSheet, "Medical Procedure", rowIndex),
                        rowIndex -> MedicalProcedureWorkflowDM.addProcedure(driver, procedureSheet, rowIndex),
                        rowFailureRecovery);
                SpreadsheetRowHelper.processRows(
                        vaccSheet,
                        workbook,
                        workbookFile,
                        rowIndex -> WorkflowSupport.hasMedicalRecordData(
                                vaccSheet, "Vaccinations", rowIndex),
                        rowIndex -> VaccinationWorkflowDM.addVaccinations(driver, vaccSheet, rowIndex),
                        rowFailureRecovery);
                SpreadsheetRowHelper.processRows(
                        diagSheet,
                        workbook,
                        workbookFile,
                        rowIndex -> WorkflowSupport.hasMedicalRecordData(
                                diagSheet, "Diagnostics", rowIndex),
                        rowIndex -> DiagnosticsWorkflowDM.addDiagnostics(driver, diagSheet, rowIndex),
                        rowFailureRecovery);
                SpreadsheetRowHelper.processRows(
                        medCheckSheet,
                        workbook,
                        workbookFile,
                        rowIndex -> WorkflowSupport.hasMedicalRecordData(
                                medCheckSheet, "Medical Check-Up", rowIndex),
                        rowIndex -> MedicalCheckUpWorkflowDM.addMedCheck(driver, medCheckSheet, rowIndex),
                        rowFailureRecovery);
                PrescriptionWorkflowDM.Context prescriptionContext = new PrescriptionWorkflowDM.Context();
                SpreadsheetRowHelper.processRows(
                        prescriptionSheet,
                        workbook,
                        workbookFile,
                        rowIndex -> WorkflowSupport.hasPrescriptionData(prescriptionSheet, rowIndex),
                        rowIndex -> prescriptionContext.addPrescription(driver, prescriptionSheet, rowIndex),
                        () -> {
                            prescriptionContext.resetAfterFailure();
                            rowFailureRecovery.run();
                        });
            } finally {
                driver.quit();
            }
        }
    }
}
