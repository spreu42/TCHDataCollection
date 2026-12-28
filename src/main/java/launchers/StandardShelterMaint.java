package launchers;

import helpers.WorkflowSupport;
import helpers.AddPersonSheetHelper;
import helpers.AddPersonWorkflow;
import helpers.AnimalNameHelper;
import helpers.DateHelper;
import helpers.DiagnosticRuleHelper;
import helpers.MoveSheetHelper;
import helpers.NewAnimalRuleHelper;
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

import helpers.SpreadsheetRowHelper;
import prod.CheckInWorkflow;
import prod.DiagnosticsWorkflow;
import prod.MedicalCheckUpWorkflow;
import prod.MedicalProcedureWorkflow;
import prod.MoveWorkflow;
import prod.NewAnimalWorkflow;
import prod.PrescriptionWorkflow;
import prod.VaccinationWorkflow;


public class StandardShelterMaint {
    public static void main(String[] args) throws IOException {
        run(new File("src/main/resources/DCWorkbook.xlsx"));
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
            Sheet diagSheet = workbook.getSheet("Diagnostics");
            Sheet medCheckSheet = workbook.getSheet("Medical Check-Up");
            Sheet procedureSheet = workbook.getSheet("Medical Procedure");
            Sheet prescriptionSheet = workbook.getSheet("Prescriptions");
            Sheet addPersonSheet = AddPersonSheetHelper.findSheet(workbook);
            Sheet updatesSheet = UpdatesSheetHelper.requireUpdatesSheet(workbook);
            Sheet movesSheet = MoveSheetHelper.findMovesSheet(workbook);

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
                    System.out.println("[Debug] Phase 1: Add New Person");
                    SpreadsheetRowHelper.processRows(
                            addPersonSheet,
                            workbook,
                            workbookFile,
                            rowIndex -> AddPersonWorkflow.hasData(addPersonSheet, rowIndex),
                            rowIndex -> AddPersonWorkflow.addPerson(driver, addPersonSheet, rowIndex),
                            () -> AddPersonWorkflow.recoverToPeoplePage(
                                    driver, "https://ishelter.ishelters.com"));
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
                System.out.println("[Debug] Phase 2: New Intake - Add ("
                        + totalNewAnimalRows + " row(s))");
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
                            String assignedName = NewAnimalWorkflow.addNewCat(
                                    driver,
                                    newCatSheet,
                                    rowIndex,
                                    remainingNewAnimalRows[0] == totalNewAnimalRows,
                                    false,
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
                        collectionDate);
                DiagnosticRuleHelper.addComboNeededRows(
                        checkinSheet,
                        diagSheet,
                        addedAnimalBirthDates,
                        workbook,
                        workbookFile,
                        collectionDate);
                for (int rowIndex = 1; rowIndex <= checkinSheet.getLastRowNum(); rowIndex++) {
                    if (WorkflowSupport.hasData(checkinSheet, rowIndex)
                            && !WorkflowSupport.hasCheckInCatNames(checkinSheet, rowIndex)) {
                        System.err.println("Skipping check-in row " + (rowIndex + 1)
                                + ": the cat count is filled, but the cat-name list is blank.");
                    }
                }
                System.out.println("[Debug] Phase 3: New Intake - Check-In (newlyAddedAnimalName="
                        + newlyAddedAnimalName + ")");
                String[] directCheckInAnimalName = { newlyAddedAnimalName };
                SpreadsheetRowHelper.processRows(
                        checkinSheet,
                        workbook,
                        workbookFile,
                        rowIndex -> WorkflowSupport.hasCheckInCatNames(checkinSheet, rowIndex),
                        rowIndex -> {
                            CheckInWorkflow.createCheckInRecord(
                                    driver, checkinSheet, rowIndex, directCheckInAnimalName[0]);
                            directCheckInAnimalName[0] = null;
                        },
                        () -> {
                            directCheckInAnimalName[0] = null;
                            rowFailureRecovery.run();
                        });
                System.out.println("[Debug] Phase 4: Existing Cat Updates");
                SpreadsheetRowHelper.processRows(
                        updatesSheet,
                        workbook,
                        workbookFile,
                        rowIndex -> UpdatesWorkflow.hasData(updatesSheet, rowIndex),
                        rowIndex -> UpdatesWorkflow.updateExistingCat(
                                driver, updatesSheet, rowIndex, workbook),
                        rowFailureRecovery);
                if (movesSheet != null) {
                    System.out.println("[Debug] Phase 5: Existing Cat Moves");
                    SpreadsheetRowHelper.processRows(
                            movesSheet,
                            workbook,
                            workbookFile,
                            rowIndex -> MoveWorkflow.hasData(movesSheet, rowIndex),
                            rowIndex -> MoveWorkflow.moveExistingCat(driver, movesSheet, rowIndex),
                            rowFailureRecovery);
                }
                System.out.println("[Debug] Phase 5: Medical Procedure");
                SpreadsheetRowHelper.processRows(
                        procedureSheet,
                        workbook,
                        workbookFile,
                        rowIndex -> WorkflowSupport.hasMedicalRecordData(
                                procedureSheet, "Medical Procedure", rowIndex),
                        rowIndex -> MedicalProcedureWorkflow.addProcedure(driver, procedureSheet, rowIndex),
                        rowFailureRecovery);
                System.out.println("[Debug] Phase 6: Vaccinations");
                SpreadsheetRowHelper.processRows(
                        vaccSheet,
                        workbook,
                        workbookFile,
                        rowIndex -> WorkflowSupport.hasMedicalRecordData(
                                vaccSheet, "Vaccinations", rowIndex),
                        rowIndex -> VaccinationWorkflow.addVaccinations(driver, vaccSheet, rowIndex),
                        rowFailureRecovery);
                System.out.println("[Debug] Phase 7: Diagnostics");
                SpreadsheetRowHelper.processRows(
                        diagSheet,
                        workbook,
                        workbookFile,
                        rowIndex -> WorkflowSupport.hasMedicalRecordData(
                                diagSheet, "Diagnostics", rowIndex),
                        rowIndex -> DiagnosticsWorkflow.addDiagnostics(driver, diagSheet, rowIndex),
                        rowFailureRecovery);
                System.out.println("[Debug] Phase 8: Medical Check-Up");
                SpreadsheetRowHelper.processRows(
                        medCheckSheet,
                        workbook,
                        workbookFile,
                        rowIndex -> WorkflowSupport.hasMedicalRecordData(
                                medCheckSheet, "Medical Check-Up", rowIndex),
                        rowIndex -> MedicalCheckUpWorkflow.addMedCheck(driver, medCheckSheet, rowIndex),
                        rowFailureRecovery);
                System.out.println("[Debug] Phase 9: Prescriptions");
                PrescriptionWorkflow.Context prescriptionContext = new PrescriptionWorkflow.Context();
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
                for (String warning : microchipWarnings) {
                    System.out.println("[Warning] " + warning);
                }
                driver.quit();
            }
        }
    }
}
