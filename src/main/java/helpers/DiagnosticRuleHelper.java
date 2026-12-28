package helpers;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;

import java.io.File;
import java.io.IOException;
import java.time.LocalDate;
import java.time.ZoneId;
import java.util.Date;
import java.util.HashSet;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Set;

public final class DiagnosticRuleHelper {
    private static final String COMBO_TEST = RulesHelper.COMBO_DIAGNOSTIC_TEST;
    private static final int ANIMAL_NAME_COLUMN = 0;
    private static final int NEEDED_OR_GIVEN_COLUMN = 1;
    private static final int DATE_COLUMN = 2;
    private static final int TEST_COLUMN = 3;
    private static final int CHECK_IN_NAMES_COLUMN = 1;
    private static final int CHECK_IN_DATE_COLUMN = 7;

    private DiagnosticRuleHelper() {
    }

    /**
     * Ensures each animal with a Check-In row has a Needed Combo test row. New Animal DOBs are
     * used when available; all other cats receive the two-week Check-In default. Historical
     * iShelter entries do not suppress a new entry for a returned cat. An explicit Diagnostics
     * date is retained, and a matching Given row in this run suppresses the rule.
     */
    public static void addComboNeededRows(
            Sheet checkInSheet,
            Sheet diagnosticsSheet,
            Map<String, LocalDate> newAnimalBirthDates,
            Workbook workbook,
            File workbookFile,
            LocalDate currentDate) throws IOException {
        if (currentDate == null) {
            throw new IllegalArgumentException("A current date is required for Check-In date defaults.");
        }

        boolean changed = false;
        CellStyle dateStyle = createDateStyle(workbook);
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
                // Repeated rows for one animal in this workbook run should not create duplicate Needs.
                if (animalName.isEmpty()
                        || !processedAnimalNames.add(animalName.toLowerCase(Locale.ROOT))) {
                    continue;
                }
                LocalDate dateOfBirth = findDateOfBirth(newAnimalBirthDates, animalName);
                LocalDate neededDate = RulesHelper.newCatNeededDate(
                        dateOfBirth, checkInDate, null, true);
                changed |= ensureNeededRow(
                        diagnosticsSheet, animalName, neededDate, dateStyle);
            }
        }

        if (changed) {
            SpreadsheetRowHelper.saveWorkbookNow(workbook, workbookFile);
        }
    }

    private static boolean ensureNeededRow(
            Sheet diagnosticsSheet,
            String animalName,
            LocalDate neededDate,
            CellStyle dateStyle) {
        MatchingRows matchingRows = findMatchingRows(diagnosticsSheet, animalName);
        if (matchingRows.hasGiven) {
            return false;
        }
        if (matchingRows.neededRows.size() > 1) {
            throw new IllegalStateException(
                    "Diagnostics contains multiple Needed rows for '"
                            + animalName + "' and '" + COMBO_TEST + "'.");
        }
        if (!matchingRows.neededRows.isEmpty()) {
            Row neededRow = matchingRows.neededRows.get(0);
            Cell dateCell = neededRow.getCell(DATE_COLUMN);
            LocalDate overrideDate = DateHelper.getCellValueAsDate(dateCell);
            if (overrideDate != null) {
                return false;
            }
            if (dateCell != null && !getCellValue(dateCell).trim().isEmpty()) {
                throw new IllegalArgumentException(
                        "Diagnostics!C" + (neededRow.getRowNum() + 1)
                                + " contains an invalid date for '" + animalName + "'.");
            }
            setDateCell(neededRow, DATE_COLUMN, neededDate, dateStyle);
            return true;
        }

        Row generatedRow = diagnosticsSheet.createRow(diagnosticsSheet.getLastRowNum() + 1);
        generatedRow.createCell(ANIMAL_NAME_COLUMN).setCellValue(animalName);
        generatedRow.createCell(NEEDED_OR_GIVEN_COLUMN).setCellValue("Needed");
        setDateCell(generatedRow, DATE_COLUMN, neededDate, dateStyle);
        generatedRow.createCell(TEST_COLUMN).setCellValue(COMBO_TEST);
        return true;
    }

    private static LocalDate findDateOfBirth(
            Map<String, LocalDate> newAnimalBirthDates, String animalName) {
        for (Map.Entry<String, LocalDate> entry : newAnimalBirthDates.entrySet()) {
            if (entry.getKey().equalsIgnoreCase(animalName)) {
                return entry.getValue();
            }
        }
        return null;
    }

    private static MatchingRows findMatchingRows(Sheet diagnosticsSheet, String animalName) {
        MatchingRows matchingRows = new MatchingRows();
        for (int rowIndex = 1; rowIndex <= diagnosticsSheet.getLastRowNum(); rowIndex++) {
            Row row = diagnosticsSheet.getRow(rowIndex);
            if (row == null) {
                continue;
            }
            String rowAnimal = getCellValue(row.getCell(ANIMAL_NAME_COLUMN)).trim();
            String rowTest = getCellValue(row.getCell(TEST_COLUMN)).trim();
            if (!rowAnimal.equalsIgnoreCase(animalName.trim())
                    || !rowTest.equalsIgnoreCase(COMBO_TEST)) {
                continue;
            }

            String status = getCellValue(row.getCell(NEEDED_OR_GIVEN_COLUMN)).trim();
            if ("Given".equalsIgnoreCase(status)) {
                matchingRows.hasGiven = true;
            } else if ("Needed".equalsIgnoreCase(status)) {
                matchingRows.neededRows.add(row);
            } else {
                throw new IllegalArgumentException(
                        "Diagnostics!B" + (rowIndex + 1)
                                + " must be either 'Needed' or 'Given' for '"
                                + COMBO_TEST + "'.");
            }
        }
        return matchingRows;
    }

    private static String getCellValue(Cell cell) {
        return WorkflowSupport.getCellValueAsString(cell);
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
        private boolean hasGiven;
        private final List<Row> neededRows = new java.util.ArrayList<>();
    }
}
