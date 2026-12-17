package helpers;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.DataValidation;
import org.apache.poi.ss.usermodel.DataValidationConstraint;
import org.apache.poi.ss.usermodel.DataValidationHelper;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Name;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddressList;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.File;
import java.io.FileInputStream;
import java.io.IOException;
import java.io.OutputStream;
import java.nio.file.AtomicMoveNotSupportedException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;

public final class AddPersonSheetHelper {
    private static final String SHEET_NAME = "Add New Person";
    private static final String VALIDATION_SHEET_NAME = "Add New Person Validation";
    private static final String[] HEADERS = {
            "First Name", "Middle Name", "Last Name", "Nickname", "Additional Names", "County",
            "Adopter", "Adoption applicant - closed", "Board/Coordinator", "Colony caretaker",
            "Deceased", "Employee", "Private adoption", "Sarah's Fund Recipient", "Turn-in",
            "Volunteer", "Waiting list", "Gender", "Housing Status", "Heard About Us From",
            "Home Phone", "Work Phone", "Cell Phone", "Primary Email", "Secondary Email",
            "Address Line 1", "Address Line 2", "City", "Region", "Postal Code", "Banned",
            "Birthday", "General Comments", "Hidden Comments", "Housing Comments", "Banned Comments"
    };
    private static final String[] VALIDATION_HEADERS = {
            "Gender", "Housing Status", "Heard About Us From", "Yes or No"
    };
    private static final String[][] VALIDATION_VALUES = {
            { "Female", "Male" },
            { "Apartment", "Home  - Rented", "Home - Owned" },
            { "Friend", "Internet", "Newspaper", "Other", "Petfinder" },
            { "Yes", "No" }
    };
    private static final String[] VALIDATION_NAMES = {
            "AddPersonGender", "AddPersonHousing", "AddPersonHeardFrom", "AddPersonYesNo"
    };
    private static final int VALIDATION_ROWS = 1000;

    private AddPersonSheetHelper() {
    }

    public static Sheet findSheet(Workbook workbook) {
        return workbook.getSheet(SHEET_NAME);
    }

    public static Sheet requireSheet(Workbook workbook) {
        Sheet sheet = findSheet(workbook);
        if (sheet == null) {
            throw new IllegalStateException("The workbook is missing its " + SHEET_NAME + " sheet.");
        }
        return sheet;
    }

    public static void main(String[] args) throws IOException {
        if (args.length > 0) {
            throw new IllegalArgumentException("Usage: helpers.AddPersonSheetHelper");
        }

        File productionFile = new File("src/main/resources/DCWorkbook.xlsx");
        File demoFile = new File("src/main/resources/DCWorkbookDM.xlsx");
        SpreadsheetRowHelper.ensureWorkbookClosed(productionFile);
        SpreadsheetRowHelper.ensureWorkbookClosed(demoFile);

        try (Workbook production = loadWorkbook(productionFile);
                Workbook demo = loadWorkbook(demoFile)) {
            prepareProductionWorkbook(production);
            prepareDemoWorkbook(demo);
            writeWorkbook(production, productionFile.toPath());
            writeWorkbook(demo, demoFile.toPath());
        }
    }

    private static Workbook loadWorkbook(File workbookFile) throws IOException {
        try (FileInputStream input = new FileInputStream(workbookFile)) {
            return new XSSFWorkbook(input);
        }
    }

    private static void prepareProductionWorkbook(Workbook workbook) {
        Sheet sheet = workbook.getSheet(SHEET_NAME);
        if (sheet == null) {
            sheet = workbook.createSheet(SHEET_NAME);
        }
        populateHeaders(workbook, sheet);

        Sheet validationSheet = workbook.getSheet(VALIDATION_SHEET_NAME);
        if (validationSheet == null) {
            validationSheet = workbook.createSheet(VALIDATION_SHEET_NAME);
        }
        populateValidationValues(validationSheet);
        workbook.setSheetHidden(workbook.getSheetIndex(validationSheet), true);
        for (int index = 0; index < VALIDATION_NAMES.length; index++) {
            setNamedRange(workbook, VALIDATION_NAMES[index], validationSheet, index);
        }
        if (sheet.getDataValidations().isEmpty()) {
            addPersonValidations(workbook, sheet);
        }
    }

    private static void prepareDemoWorkbook(Workbook workbook) {
        Sheet sheet = workbook.getSheet(SHEET_NAME);
        if (sheet == null) {
            sheet = workbook.createSheet(SHEET_NAME);
        }
        populateHeaders(workbook, sheet);
    }

    private static void populateHeaders(Workbook workbook, Sheet sheet) {
        Row headerRow = sheet.getRow(0);
        if (headerRow == null) {
            headerRow = sheet.createRow(0);
        }

        Font regularFont = workbook.createFont();
        regularFont.setBold(true);
        regularFont.setColor(IndexedColors.BLACK.getIndex());
        Font requiredFont = workbook.createFont();
        requiredFont.setBold(true);
        requiredFont.setColor(IndexedColors.RED.getIndex());
        CellStyle regularStyle = workbook.createCellStyle();
        regularStyle.setFont(regularFont);
        regularStyle.setWrapText(true);
        CellStyle requiredStyle = workbook.createCellStyle();
        requiredStyle.setFont(requiredFont);
        requiredStyle.setWrapText(true);

        for (int columnIndex = 0; columnIndex < HEADERS.length; columnIndex++) {
            Cell cell = headerRow.getCell(columnIndex);
            if (cell == null) {
                cell = headerRow.createCell(columnIndex);
            }
            cell.setCellValue(HEADERS[columnIndex]);
            cell.setCellStyle(columnIndex == 0 || columnIndex == 2 ? requiredStyle : regularStyle);
            sheet.setColumnWidth(columnIndex, 22 * 256);
        }
        sheet.setColumnWidth(0, 18 * 256);
        sheet.setColumnWidth(2, 18 * 256);
        sheet.setColumnWidth(7, 30 * 256);
        sheet.setColumnWidth(8, 24 * 256);
        sheet.setColumnWidth(13, 27 * 256);
        sheet.setColumnWidth(19, 26 * 256);
        for (int columnIndex = 32; columnIndex < HEADERS.length; columnIndex++) {
            sheet.setColumnWidth(columnIndex, 32 * 256);
        }
        if (sheet.getPaneInformation() == null) {
            sheet.createFreezePane(0, 1);
        }

        CellStyle dateStyle = workbook.createCellStyle();
        dateStyle.setDataFormat(workbook.createDataFormat().getFormat("mm/dd/yyyy"));
        sheet.setDefaultColumnStyle(30, dateStyle);
        sheet.setDefaultColumnStyle(31, dateStyle);
    }

    private static void populateValidationValues(Sheet sheet) {
        for (int rowIndex = sheet.getLastRowNum(); rowIndex >= 0; rowIndex--) {
            Row row = sheet.getRow(rowIndex);
            if (row != null) {
                sheet.removeRow(row);
            }
        }
        for (int columnIndex = 0; columnIndex < VALIDATION_HEADERS.length; columnIndex++) {
            Row header = sheet.getRow(0);
            if (header == null) {
                header = sheet.createRow(0);
            }
            header.createCell(columnIndex).setCellValue(VALIDATION_HEADERS[columnIndex]);
            for (int itemIndex = 0; itemIndex < VALIDATION_VALUES[columnIndex].length; itemIndex++) {
                Row row = sheet.getRow(itemIndex + 1);
                if (row == null) {
                    row = sheet.createRow(itemIndex + 1);
                }
                row.createCell(columnIndex).setCellValue(VALIDATION_VALUES[columnIndex][itemIndex]);
            }
            sheet.setColumnWidth(columnIndex, 30 * 256);
        }
    }

    private static void setNamedRange(Workbook workbook, String name, Sheet sheet, int columnIndex) {
        String column = CellReference.convertNumToColString(columnIndex);
        Name namedRange = workbook.getName(name);
        if (namedRange == null) {
            namedRange = workbook.createName();
            namedRange.setNameName(name);
        }
        namedRange.setRefersToFormula("'" + sheet.getSheetName() + "'!$"
                + column + "$2:$" + column + "$" + (VALIDATION_VALUES[columnIndex].length + 1));
    }

    private static void addPersonValidations(Workbook workbook, Sheet sheet) {
        for (int columnIndex = 6; columnIndex <= 16; columnIndex++) {
            addListValidation(sheet, columnIndex, "AddPersonYesNo");
        }
        addListValidation(sheet, 17, "AddPersonGender");
        addListValidation(sheet, 18, "AddPersonHousing");
        addListValidation(sheet, 19, "AddPersonHeardFrom");
        addDateValidation(sheet, 30);
        addDateValidation(sheet, 31);
        addRequiredTextValidation(sheet, 0);
        addRequiredTextValidation(sheet, 2);
    }

    private static void addListValidation(Sheet sheet, int columnIndex, String namedRange) {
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
                DataValidationConstraint.OperatorType.GREATER_OR_EQUAL, "1", null, "mm/dd/yyyy");
        DataValidation validation = helper.createValidation(
                constraint, new CellRangeAddressList(1, VALIDATION_ROWS, columnIndex, columnIndex));
        validation.setEmptyCellAllowed(true);
        validation.setShowErrorBox(true);
        sheet.addValidationData(validation);
    }

    private static void addRequiredTextValidation(Sheet sheet, int columnIndex) {
        DataValidationHelper helper = sheet.getDataValidationHelper();
        DataValidationConstraint constraint = helper.createTextLengthConstraint(
                DataValidationConstraint.OperatorType.GREATER_THAN, "0", null);
        DataValidation validation = helper.createValidation(
                constraint, new CellRangeAddressList(1, VALIDATION_ROWS, columnIndex, columnIndex));
        validation.setEmptyCellAllowed(false);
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
