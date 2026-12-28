package helpers;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DataValidation;
import org.apache.poi.ss.usermodel.DataValidationConstraint;
import org.apache.poi.ss.usermodel.DataValidationHelper;
import org.apache.poi.ss.usermodel.Name;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddressList;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.File;
import java.io.FileInputStream;
import java.io.IOException;
import java.io.OutputStream;
import java.nio.file.AtomicMoveNotSupportedException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.util.ArrayList;
import java.util.List;

public final class UpdatesSheetHelper {
    public static final String UPDATES_SHEET_NAME = "Existing Cat Updates";
    private static final String LEGACY_UPDATES_SHEET_NAME = "Updates";
    private static final String VALIDATION_SHEET_NAME = "Updates Validation";
    private static final String[] HEADERS = {
            "Current Name",
            "New Name",
            "Primary Breed",
            "Status",
            "Gender",
            "Primary Color",
            "Status Change Date",
            "Ready to be Adopted",
            "Display on the Web",
            "Distinctive Features",
            "General Comments",
            "Hidden Comments",
            "Change Prescription - Add new on Prescriptions Sheet",
            "End Prescription",
            "Prescription Change Date"
    };
    private static final String[] VALIDATION_NAMES = {
            "UpdatesPrimaryBreed",
            "UpdatesStatus",
            "UpdatesGender",
            "UpdatesPrimaryColor",
            "UpdatesYesNo",
            "UpdatesMedication"
    };
    private static final String[] VALIDATION_HEADERS = {
            "Primary Breed",
            "Status",
            "Gender",
            "Primary Color",
            "Yes or No",
            "Medication"
    };
    private static final int[] SOURCE_VALIDATION_COLUMNS = { 0, 2, 3, 4, 24, 25 };
    private static final int[] NEW_ANIMAL_HEADER_COLUMNS = { 0, 0, 3, 8, 10, 11, 9, 6, 7, 20, 18, 19, 0, 0, 9 };
    private static final int VALIDATION_ROWS = 1000;

    private UpdatesSheetHelper() {
    }

    public static Sheet requireUpdatesSheet(Workbook workbook) {
        Sheet updatesSheet = workbook.getSheet(UPDATES_SHEET_NAME);
        if (updatesSheet == null) {
            updatesSheet = workbook.getSheet(LEGACY_UPDATES_SHEET_NAME);
        }
        if (updatesSheet == null) {
            throw new IllegalStateException(
                    "The workbook is missing its Existing Cat Updates sheet. Run "
                            + "helpers.UpdatesSheetHelper to prepare the workbook template.");
        }
        return updatesSheet;
    }

    public static void main(String[] args) throws IOException {
        if (args.length > 0) {
            throw new IllegalArgumentException("Usage: helpers.UpdatesSheetHelper");
        }

        File productionFile = new File("src/main/resources/DCWorkbook.xlsx");
        File demoFile = new File("src/main/resources/DCWorkbookDM.xlsx");
        SpreadsheetRowHelper.ensureWorkbookClosed(productionFile);
        SpreadsheetRowHelper.ensureWorkbookClosed(demoFile);

        try (Workbook production = loadWorkbook(productionFile);
                Workbook demo = loadWorkbook(demoFile)) {
            Sheet sourceValidation = production.getSheet("Data Validation");
            if (sourceValidation == null) {
                throw new IllegalStateException(
                        "Production workbook is missing its Data Validation sheet.");
            }

            prepareWorkbook(production, sourceValidation);
            prepareWorkbook(demo, sourceValidation);
            writeWorkbook(production, productionFile.toPath());
            writeWorkbook(demo, demoFile.toPath());
            File templateFile = new File("src/main/resources/templates/DCWorkbook.xlsx");
            if (templateFile.getParentFile() != null) {
                templateFile.getParentFile().mkdirs();
            }
            Files.copy(productionFile.toPath(), templateFile.toPath(),
                    StandardCopyOption.REPLACE_EXISTING);
        }
    }

    private static Workbook loadWorkbook(File workbookFile) throws IOException {
        try (FileInputStream input = new FileInputStream(workbookFile)) {
            return new XSSFWorkbook(input);
        }
    }

    private static void prepareWorkbook(Workbook workbook, Sheet sourceValidation) {
        Sheet validationSheet = workbook.getSheet(VALIDATION_SHEET_NAME);
        if (validationSheet == null) {
            validationSheet = workbook.createSheet(VALIDATION_SHEET_NAME);
        }
        List<List<String>> validationValues = getValidationValues(sourceValidation);
        populateValidationSheet(validationSheet, validationValues);
        workbook.setSheetHidden(workbook.getSheetIndex(validationSheet), true);

        for (int index = 0; index < VALIDATION_NAMES.length; index++) {
            setNamedRange(workbook, VALIDATION_NAMES[index], validationSheet,
                    index, validationValues.get(index).size());
        }

        Sheet updatesSheet = workbook.getSheet(UPDATES_SHEET_NAME);
        if (updatesSheet == null) {
            updatesSheet = workbook.createSheet(UPDATES_SHEET_NAME);
        }
        populateUpdatesSheet(workbook, updatesSheet);
    }

    private static List<List<String>> getValidationValues(Sheet sourceValidation) {
        List<List<String>> values = new ArrayList<>();
        for (int columnIndex : SOURCE_VALIDATION_COLUMNS) {
            List<String> columnValues = new ArrayList<>();
            for (int rowIndex = 1; rowIndex <= sourceValidation.getLastRowNum(); rowIndex++) {
                String value = WorkflowSupport.getCellValueAsString(
                        sourceValidation.getRow(rowIndex) == null
                                ? null
                                : sourceValidation.getRow(rowIndex).getCell(columnIndex)).trim();
                if (value.isEmpty()) {
                    continue;
                }
                if (columnIndex == 24
                        && !"Yes".equalsIgnoreCase(value)
                        && !"No".equalsIgnoreCase(value)) {
                    continue;
                }
                if (!columnValues.contains(value)) {
                    columnValues.add(value);
                }
            }
            if (columnValues.isEmpty()) {
                throw new IllegalStateException(
                        "Could not find validation values for source column "
                                + (columnIndex + 1) + " in the production workbook.");
            }
            values.add(columnValues);
        }
        return values;
    }

    private static void populateValidationSheet(
            Sheet validationSheet, List<List<String>> validationValues) {
        for (int columnIndex = 0; columnIndex < VALIDATION_HEADERS.length; columnIndex++) {
            Row headerRow = validationSheet.getRow(0);
            if (headerRow == null) {
                headerRow = validationSheet.createRow(0);
            }
            headerRow.createCell(columnIndex).setCellValue(VALIDATION_HEADERS[columnIndex]);
            List<String> columnValues = validationValues.get(columnIndex);
            for (int valueIndex = 0; valueIndex < columnValues.size(); valueIndex++) {
                Row row = validationSheet.getRow(valueIndex + 1);
                if (row == null) {
                    row = validationSheet.createRow(valueIndex + 1);
                }
                row.createCell(columnIndex).setCellValue(columnValues.get(valueIndex));
            }
            validationSheet.setColumnWidth(columnIndex, 32 * 256);
        }
    }

    private static void setNamedRange(
            Workbook workbook, String name, Sheet sheet, int columnIndex, int itemCount) {
        String column = org.apache.poi.ss.util.CellReference.convertNumToColString(columnIndex);
        Name namedRange = workbook.getName(name);
        if (namedRange == null) {
            namedRange = workbook.createName();
            namedRange.setNameName(name);
        }
        namedRange.setRefersToFormula("'" + sheet.getSheetName() + "'!$"
                + column + "$2:$" + column + "$" + (itemCount + 1));
    }

    private static void populateUpdatesSheet(Workbook workbook, Sheet updatesSheet) {
        Row headerRow = updatesSheet.getRow(0);
        if (headerRow == null) {
            headerRow = updatesSheet.createRow(0);
        }
        Sheet newAnimalSheet = workbook.getSheet("New Intake - Add");
        for (int columnIndex = 0; columnIndex < HEADERS.length; columnIndex++) {
            Cell headerCell = headerRow.getCell(columnIndex);
            if (headerCell == null) {
                headerCell = headerRow.createCell(columnIndex);
            }
            headerCell.setCellValue(HEADERS[columnIndex]);
            if (newAnimalSheet != null) {
                Row templateHeader = newAnimalSheet.getRow(0);
                Cell templateCell = templateHeader == null
                        ? null
                        : templateHeader.getCell(NEW_ANIMAL_HEADER_COLUMNS[columnIndex]);
                if (templateCell != null) {
                    headerCell.setCellStyle(templateCell.getCellStyle());
                }
            }
        }
        if (updatesSheet.getPaneInformation() == null) {
            updatesSheet.createFreezePane(0, 1);
        }
        int[] widths = { 26, 26, 30, 30, 20, 30, 24, 28, 24, 36, 36, 36, 42, 30, 26 };
        for (int columnIndex = 0; columnIndex < widths.length; columnIndex++) {
            updatesSheet.setColumnWidth(columnIndex, widths[columnIndex] * 256);
        }

        if (newAnimalSheet != null) {
            Row templateData = newAnimalSheet.getRow(1);
            Cell dateTemplate = templateData == null ? null : templateData.getCell(9);
            if (dateTemplate != null) {
                updatesSheet.setDefaultColumnStyle(6, dateTemplate.getCellStyle());
                updatesSheet.setDefaultColumnStyle(14, dateTemplate.getCellStyle());
            }
        }

        if (updatesSheet instanceof org.apache.poi.xssf.usermodel.XSSFSheet xssfUpdates) {
            xssfUpdates.getCTWorksheet().unsetDataValidations();
        }
        addListValidation(workbook, updatesSheet, 2, "UpdatesPrimaryBreed");
        addListValidation(workbook, updatesSheet, 3, "UpdatesStatus");
        addListValidation(workbook, updatesSheet, 4, "UpdatesGender");
        addListValidation(workbook, updatesSheet, 5, "UpdatesPrimaryColor");
        addListValidation(workbook, updatesSheet, 7, "UpdatesYesNo");
        addListValidation(workbook, updatesSheet, 8, "UpdatesYesNo");
        addListValidation(workbook, updatesSheet, 12, "UpdatesMedication");
        addListValidation(workbook, updatesSheet, 13, "UpdatesMedication");
        addDateValidation(updatesSheet, 6);
        addDateValidation(updatesSheet, 14);
        addTextRequiredValidation(updatesSheet, 0);
        removeFormattingOnlyRows(updatesSheet);
    }

    private static void removeFormattingOnlyRows(Sheet sheet) {
        for (int rowIndex = sheet.getLastRowNum(); rowIndex > 0; rowIndex--) {
            Row row = sheet.getRow(rowIndex);
            if (row == null) {
                continue;
            }
            boolean hasValues = false;
            for (Cell cell : row) {
                CellType cellType = cell.getCellType();
                if (cellType == CellType.STRING) {
                    if (!cell.getStringCellValue().trim().isEmpty()) {
                        hasValues = true;
                        break;
                    }
                } else if (cellType != CellType.BLANK && cellType != CellType._NONE) {
                    hasValues = true;
                    break;
                }
            }
            if (!hasValues) {
                sheet.removeRow(row);
            }
        }
    }

    private static void addListValidation(
            Workbook workbook, Sheet sheet, int columnIndex, String namedRange) {
        DataValidationHelper helper = sheet.getDataValidationHelper();
        DataValidationConstraint constraint = helper.createFormulaListConstraint(namedRange);
        DataValidation validation = helper.createValidation(
                constraint, new CellRangeAddressList(1, VALIDATION_ROWS, columnIndex, columnIndex));
        validation.setShowErrorBox(true);
        sheet.addValidationData(validation);
    }

    private static void addDateValidation(Sheet sheet, int columnIndex) {
        DataValidationHelper helper = sheet.getDataValidationHelper();
        DataValidationConstraint constraint = helper.createDateConstraint(
                DataValidationConstraint.OperatorType.GREATER_OR_EQUAL,
                "1",
                null,
                "MM/dd/yyyy");
        DataValidation validation = helper.createValidation(
                constraint, new CellRangeAddressList(1, VALIDATION_ROWS, columnIndex, columnIndex));
        validation.setEmptyCellAllowed(true);
        validation.setShowErrorBox(true);
        sheet.addValidationData(validation);
    }

    private static void addTextRequiredValidation(Sheet sheet, int columnIndex) {
        DataValidationHelper helper = sheet.getDataValidationHelper();
        DataValidationConstraint constraint = helper.createTextLengthConstraint(
                DataValidationConstraint.OperatorType.GREATER_THAN, "0", null);
        DataValidation validation = helper.createValidation(
                constraint, new CellRangeAddressList(1, VALIDATION_ROWS, columnIndex, columnIndex));
        validation.setEmptyCellAllowed(true);
        validation.setShowErrorBox(true);
        sheet.addValidationData(validation);
    }

    private static void writeWorkbook(Workbook workbook, Path workbookPath) throws IOException {
        Path temporaryPath = Files.createTempFile(
                workbookPath.getParent(), workbookPath.getFileName().toString(), ".tmp");
        try {
            try (OutputStream output = Files.newOutputStream(temporaryPath)) {
                workbook.write(output);
            }
            try {
                Files.move(temporaryPath, workbookPath,
                        StandardCopyOption.ATOMIC_MOVE, StandardCopyOption.REPLACE_EXISTING);
            } catch (AtomicMoveNotSupportedException e) {
                Files.move(temporaryPath, workbookPath, StandardCopyOption.REPLACE_EXISTING);
            }
        } finally {
            Files.deleteIfExists(temporaryPath);
        }
    }
}
