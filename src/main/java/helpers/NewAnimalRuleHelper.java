package helpers;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellReference;

import java.io.File;
import java.io.IOException;
import java.time.LocalDate;
import java.time.ZoneId;
import java.util.ArrayList;
import java.util.Date;
import java.util.HashSet;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Set;

public final class NewAnimalRuleHelper {
    private static final int ANIMAL_NAME_COLUMN = 0;
    private static final int STATUS_COLUMN = 1;
    private static final int DATE_COLUMN = 2;
    private static final int TYPE_COLUMN = 3;
    private static final int CHECK_IN_NAMES_COLUMN = 1;
    private static final int CHECK_IN_DATE_COLUMN = 7;

    private NewAnimalRuleHelper() {
    }

    /**
     * Adds the new-animal procedure and first-vaccination Needed rows to production sheets.
     * Explicit Needed dates are retained, completed rows suppress generated entries, and
     * individual microchip or spay/neuter rows suppress the combined procedure.
     */
    public static void addNeededRows(
            Sheet checkInSheet,
            Sheet procedureSheet,
            Sheet vaccinationSheet,
            Map<String, LocalDate> newAnimalBirthDates,
            Workbook workbook,
            File workbookFile,
            LocalDate currentDate) throws IOException {
        addNeededRows(
                checkInSheet,
                procedureSheet,
                vaccinationSheet,
                newAnimalBirthDates,
                workbook,
                workbookFile,
                currentDate,
                false);
    }

    public static void addNeededRows(
            Sheet checkInSheet,
            Sheet procedureSheet,
            Sheet vaccinationSheet,
            Map<String, LocalDate> newAnimalBirthDates,
            Workbook workbook,
            File workbookFile,
            LocalDate currentDate,
            boolean isTnrWorkflow) throws IOException {
        if (currentDate == null) {
            throw new IllegalArgumentException("A current date is required for Check-In date defaults.");
        }

        CellStyle dateStyle = createDateStyle(workbook);
        boolean changed = false;
        Set<String> processedAnimalNames = new HashSet<>();
        for (int rowIndex = 1; rowIndex <= checkInSheet.getLastRowNum(); rowIndex++) {
            String catNames = WorkflowSupport.getCellValueAsString(
                    WorkflowSupport.getCell(checkInSheet, rowIndex, CHECK_IN_NAMES_COLUMN));
            LocalDate checkInDate = DateHelper.getCellValueAsDate(
                    WorkflowSupport.getCell(checkInSheet, rowIndex, CHECK_IN_DATE_COLUMN));
            if (checkInDate == null) {
                checkInDate = currentDate;
            } else if (checkInDate.isAfter(currentDate)) {
                throw new IllegalArgumentException(
                        "New Intake - Check-In row " + (rowIndex + 1)
                                + " has a future Check-In date (" + checkInDate
                                + "). Check-ins cannot happen as of a future date.");
            }

            for (String enteredName : catNames.split(";")) {
                String animalName = enteredName.trim();
                if (animalName.isEmpty()
                        || !processedAnimalNames.add(animalName.toLowerCase(Locale.ROOT))) {
                    continue;
                }
                LocalDate dateOfBirth = findDateOfBirth(newAnimalBirthDates, animalName);

                LocalDate procedureDate = RulesHelper.newCatNeededDate(
                        dateOfBirth, checkInDate, null, !isTnrWorkflow);
                changed |= ensureProcedureRow(
                        procedureSheet, animalName, procedureDate, dateStyle);

                String vaccineType = isTnrWorkflow
                        ? RulesHelper.TNR_FIRST_VACCINE
                        : RulesHelper.firstVaccinationType(dateOfBirth, checkInDate);
                LocalDate vaccinationDate = RulesHelper.firstVaccinationNeededDate(
                        dateOfBirth, checkInDate, null);
                changed |= ensureNeededRow(
                        vaccinationSheet,
                        animalName,
                        vaccineType,
                        vaccinationDate,
                        "Given",
                        "Vaccinations",
                        dateStyle);
            }
        }

        if (changed) {
            SpreadsheetRowHelper.saveWorkbookNow(workbook, workbookFile);
        }
    }

    private static LocalDate findDateOfBirth(
            Map<String, LocalDate> newAnimalBirthDates, String animalName) {
        if (newAnimalBirthDates == null || newAnimalBirthDates.isEmpty()) {
            return null;
        }
        LocalDate exactMatch = newAnimalBirthDates.get(animalName);
        if (exactMatch != null) {
            return exactMatch;
        }
        for (Map.Entry<String, LocalDate> entry : newAnimalBirthDates.entrySet()) {
            if (entry.getKey() != null
                    && entry.getKey().trim().equalsIgnoreCase(animalName.trim())) {
                return entry.getValue();
            }
        }
        return null;
    }

    private static boolean ensureProcedureRow(
            Sheet procedureSheet,
            String animalName,
            LocalDate neededDate,
            CellStyle dateStyle) {
        if (hasIndividualProcedureRow(procedureSheet, animalName)) {
            return false;
        }
        return ensureNeededRow(
                procedureSheet,
                animalName,
                RulesHelper.COMBINED_SPAY_NEUTER_MICROCHIP_PROCEDURE,
                neededDate,
                "Performed",
                "Medical Procedure",
                dateStyle);
    }

    private static boolean ensureNeededRow(
            Sheet sheet,
            String animalName,
            String type,
            LocalDate neededDate,
            String completedStatus,
            String sheetName,
            CellStyle dateStyle) {
        MatchingRows matchingRows = findMatchingRows(sheet, animalName, type, completedStatus, sheetName);
        if (matchingRows.hasCompleted) {
            return false;
        }
        if (matchingRows.neededRows.size() > 1) {
            throw new IllegalStateException(
                    sheetName + " contains multiple Needed rows for '" + animalName + "' and '" + type + "'.");
        }
        if (!matchingRows.neededRows.isEmpty()) {
            Row neededRow = matchingRows.neededRows.get(0);
            Cell dateCell = neededRow.getCell(DATE_COLUMN);
            if (DateHelper.getCellValueAsDate(dateCell) != null) {
                return false;
            }
            if (dateCell != null && !WorkflowSupport.getCellValueAsString(dateCell).trim().isEmpty()) {
                throw new IllegalArgumentException(
                        sheetName + "!" + CellReference.convertNumToColString(DATE_COLUMN)
                                + (neededRow.getRowNum() + 1)
                                + " contains an invalid date for '" + animalName + "'.");
            }
            setDateCell(neededRow, DATE_COLUMN, neededDate, dateStyle);
            return true;
        }

        Row generatedRow = sheet.createRow(sheet.getLastRowNum() + 1);
        generatedRow.createCell(ANIMAL_NAME_COLUMN).setCellValue(animalName);
        generatedRow.createCell(STATUS_COLUMN).setCellValue("Needed");
        setDateCell(generatedRow, DATE_COLUMN, neededDate, dateStyle);
        generatedRow.createCell(TYPE_COLUMN).setCellValue(type);
        return true;
    }

    private static MatchingRows findMatchingRows(
            Sheet sheet, String animalName, String type, String completedStatus, String sheetName) {
        MatchingRows matchingRows = new MatchingRows();
        for (int rowIndex = 1; rowIndex <= sheet.getLastRowNum(); rowIndex++) {
            Row row = sheet.getRow(rowIndex);
            if (row == null
                    || !WorkflowSupport.getCellValueAsString(row.getCell(ANIMAL_NAME_COLUMN))
                            .trim().equalsIgnoreCase(animalName.trim())
                    || !WorkflowSupport.getCellValueAsString(row.getCell(TYPE_COLUMN))
                            .trim().equalsIgnoreCase(type)) {
                continue;
            }

            String status = WorkflowSupport.getCellValueAsString(row.getCell(STATUS_COLUMN)).trim();
            if (completedStatus.equalsIgnoreCase(status)) {
                matchingRows.hasCompleted = true;
            } else if ("Needed".equalsIgnoreCase(status)) {
                matchingRows.neededRows.add(row);
            } else {
                throw new IllegalArgumentException(
                        sheetName + "!B" + (rowIndex + 1)
                                + " must be either 'Needed' or '" + completedStatus
                                + "' for '" + type + "'.");
            }
        }
        return matchingRows;
    }

    private static boolean hasIndividualProcedureRow(Sheet procedureSheet, String animalName) {
        for (int rowIndex = 1; rowIndex <= procedureSheet.getLastRowNum(); rowIndex++) {
            Row row = procedureSheet.getRow(rowIndex);
            if (row == null
                    || !WorkflowSupport.getCellValueAsString(row.getCell(ANIMAL_NAME_COLUMN))
                            .trim().equalsIgnoreCase(animalName.trim())) {
                continue;
            }

            String procedureType = WorkflowSupport.getCellValueAsString(row.getCell(TYPE_COLUMN)).trim();
            if (RulesHelper.INDIVIDUAL_MICROCHIP_PROCEDURE.equalsIgnoreCase(procedureType)
                    || RulesHelper.INDIVIDUAL_SPAY_NEUTER_PROCEDURE.equalsIgnoreCase(procedureType)) {
                return true;
            }
        }
        return false;
    }

    private static CellStyle createDateStyle(Workbook workbook) {
        CellStyle dateStyle = workbook.createCellStyle();
        dateStyle.setDataFormat(
                workbook.getCreationHelper().createDataFormat().getFormat("mm/dd/yyyy"));
        return dateStyle;
    }

    private static void setDateCell(Row row, int columnIndex, LocalDate date, CellStyle dateStyle) {
        Cell cell = row.getCell(columnIndex);
        if (cell == null) {
            cell = row.createCell(columnIndex);
        }
        Date value = Date.from(date.atStartOfDay(ZoneId.systemDefault()).toInstant());
        cell.setCellValue(value);
        cell.setCellStyle(dateStyle);
    }

    private static final class MatchingRows {
        private boolean hasCompleted;
        private final List<Row> neededRows = new ArrayList<>();
    }
}
