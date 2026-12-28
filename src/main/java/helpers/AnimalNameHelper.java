package helpers;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;

import java.util.Map;
import java.util.TreeMap;

public final class AnimalNameHelper {
    private static final String[] WORKFLOW_SHEETS = {
            "Vaccinations",
            "Diagnostics",
            "Medical Check-Up",
            "Medical Procedure",
            "Prescriptions"
    };

    private AnimalNameHelper() {
    }

    public static void validateUniqueNewAnimalNames(Sheet newAnimalSheet) {
        Map<String, Integer> firstRows = new TreeMap<>(String.CASE_INSENSITIVE_ORDER);
        for (int rowIndex = 1; rowIndex <= newAnimalSheet.getLastRowNum(); rowIndex++) {
            if (!WorkflowSupport.hasData(newAnimalSheet, rowIndex)) {
                continue;
            }

            String animalName = WorkflowSupport.getCellValueAsString(
                    WorkflowSupport.getCell(newAnimalSheet, rowIndex, 0)).trim();
            Integer firstRow = firstRows.putIfAbsent(animalName, rowIndex + 1);
            if (firstRow != null) {
                throw new IllegalArgumentException(
                        "New Intake - Add rows " + firstRow + " and " + (rowIndex + 1)
                                + " both request the name '" + animalName
                                + "'. Their downstream workflow assignments cannot be distinguished.");
            }
        }
    }

    public static boolean replaceAnimalNameAssignments(
            Workbook workbook, Map<String, String> requestedToAssignedNames) {
        return replaceAnimalNameAssignments(workbook, requestedToAssignedNames, false);
    }

    public static boolean replaceExistingAnimalNameAssignments(
            Workbook workbook, Map<String, String> oldToNewNames) {
        return replaceAnimalNameAssignments(workbook, oldToNewNames, true);
    }

    private static boolean replaceAnimalNameAssignments(
            Workbook workbook,
            Map<String, String> requestedToAssignedNames,
            boolean includeUpdatesSheet) {
        Map<String, String> replacements =
                new TreeMap<>(String.CASE_INSENSITIVE_ORDER);
        for (Map.Entry<String, String> entry : requestedToAssignedNames.entrySet()) {
            String requestedName = entry.getKey() == null ? "" : entry.getKey().trim();
            String assignedName = entry.getValue() == null ? "" : entry.getValue().trim();
            if (requestedName.isEmpty() || assignedName.isEmpty()
                    || requestedName.equalsIgnoreCase(assignedName)) {
                continue;
            }

            String previousAssignment = replacements.putIfAbsent(requestedName, assignedName);
            if (previousAssignment != null
                    && !previousAssignment.equalsIgnoreCase(assignedName)) {
                throw new IllegalArgumentException(
                        "The requested name '" + requestedName
                                + "' maps to more than one new animal name.");
            }
        }
        if (replacements.isEmpty()) {
            return false;
        }

        boolean changed = false;
        for (String sheetName : WORKFLOW_SHEETS) {
            Sheet sheet = workbook.getSheet(sheetName);
            if (sheet == null) {
                continue;
            }
            for (Row row : sheet) {
                changed |= replaceNameCell(row.getCell(0), replacements);
            }
        }

        Sheet checkInSheet = workbook.getSheet("New Intake - Check-In");
        if (checkInSheet != null) {
            for (Row row : checkInSheet) {
                changed |= replaceNameListCell(row.getCell(1), replacements);
                changed |= replaceNameCell(row.getCell(17), replacements);
            }
        }
        Sheet releaseSheet = workbook.getSheet("Release Info");
        if (releaseSheet != null) {
            for (Row row : releaseSheet) {
                changed |= replaceNameListCell(row.getCell(1), replacements);
            }
        }
        if (includeUpdatesSheet) {
            Sheet updatesSheet = workbook.getSheet(UpdatesSheetHelper.UPDATES_SHEET_NAME);
            if (updatesSheet == null) {
                updatesSheet = workbook.getSheet("Updates");
            }
            if (updatesSheet != null) {
                for (Row row : updatesSheet) {
                    changed |= replaceNameCell(row.getCell(0), replacements);
                }
            }
            Sheet movesSheet = MoveSheetHelper.findMovesSheet(workbook);
            if (movesSheet != null) {
                for (Row row : movesSheet) {
                    changed |= replaceNameListCell(row.getCell(0), replacements);
                }
            }
        }
        return changed;
    }

    private static boolean replaceNameCell(Cell cell, Map<String, String> replacements) {
        if (cell == null || cell.getCellType() != CellType.STRING) {
            return false;
        }
        String originalValue = cell.getStringCellValue();
        String replacement = replaceNameToken(originalValue, replacements);
        if (originalValue.equals(replacement)) {
            return false;
        }
        cell.setCellValue(replacement);
        return true;
    }

    private static boolean replaceNameListCell(Cell cell, Map<String, String> replacements) {
        if (cell == null || cell.getCellType() != CellType.STRING) {
            return false;
        }

        String originalValue = cell.getStringCellValue();
        StringBuilder replacement = new StringBuilder(originalValue.length());
        int segmentStart = 0;
        for (int index = 0; index <= originalValue.length(); index++) {
            if (index == originalValue.length() || originalValue.charAt(index) == ';') {
                replacement.append(replaceNameToken(
                        originalValue.substring(segmentStart, index), replacements));
                if (index < originalValue.length()) {
                    replacement.append(';');
                }
                segmentStart = index + 1;
            }
        }

        String replacedValue = replacement.toString();
        if (originalValue.equals(replacedValue)) {
            return false;
        }
        cell.setCellValue(replacedValue);
        return true;
    }

    private static String replaceNameToken(String value, Map<String, String> replacements) {
        int start = 0;
        int end = value.length();
        while (start < end && Character.isWhitespace(value.charAt(start))) {
            start++;
        }
        while (end > start && Character.isWhitespace(value.charAt(end - 1))) {
            end--;
        }
        String replacement = replacements.get(value.substring(start, end));
        if (replacement == null) {
            return value;
        }
        return value.substring(0, start) + replacement + value.substring(end);
    }
}
