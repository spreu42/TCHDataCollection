package helpers;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.CellType;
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
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.File;
import java.io.FileInputStream;
import java.io.IOException;
import java.io.OutputStream;
import java.nio.file.AtomicMoveNotSupportedException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.util.List;

/**
 * Prepares the "Existing Cat Updates" rename and the "Existing Cat Moves" sheet
 * (plus Data Validation lists) in DCWorkbook.xlsx, templates/DCWorkbook.xlsx,
 * and DCWorkbookDM.xlsx.
 */
public final class MoveSheetHelper {
    public static final String MOVES_SHEET_NAME = "Existing Cat Moves";
    private static final String VALIDATION_SHEET_NAME = "Data Validation";
    private static final int VALIDATION_ROWS = 1000;

    private static final String[] HEADERS = {
            "# of Cats",
            "Cat Name(s) (separate by ';')",
            "Currently With",
            "Date Moved",
            "Moved By",
            "Location",
            "Sub-Location",
            "General Comments",
            "Hidden Comments"
    };

    private static final List<String> MOVED_BY_OPTIONS = List.of(
            "Deb Black",
            "Heidi Borden",
            "Meredith Cartwright",
            "Isabella Castillero",
            "Data Collection",
            "Julie Dahlke",
            "Dana Hunzeker",
            "Tina Kage",
            "Suzie Meierdierks",
            "Christine Nieman",
            "Sandi Nieveen",
            "Summer Preuit",
            "Faye Stevens",
            "Martha Stoddard",
            "Sophie Travis",
            "Cindy Wenzl",
            "Laura Wong");

    private static final List<String> LOCATION_OPTIONS = List.of(
            "\"O\" Street Shelter",
            "All Feline Hospital",
            "Amy B's House",
            "Cat's Pajamas",
            "Foster a Feline Friend",
            "Foster Home",
            "Long-Term Foster",
            "Nebraska Animal Medical Center",
            "Other  Vet",
            "PetSmart North",
            "Petsmart South",
            "Pitts Veterinary Hospital",
            "Rainbow Bridge",
            "Short-Term Foster",
            "TNR colony",
            "Unknown",
            "Wachal Pet Health",
            "Williamsburg Animal Hospital",
            "With Adopter");

    private static final List<String> SUB_LOCATION_OPTIONS = List.of(
            "B1", "B2", "B3", "B4", "B5", "B6", "B7",
            "G1", "G10", "G2", "G3", "G4", "G5", "G6", "G7", "G8", "G9",
            "P1", "P10", "P11", "P12", "P13", "P14", "P15", "P16", "P17",
            "P2", "P2/P3", "P3", "P4", "P5", "P6", "P7", "P8", "P9",
            "Q1", "Q2",
            "A-4", "Belmont", "K-State", "NAMC", "Pitts");

    private MoveSheetHelper() {
    }

    public static Sheet findMovesSheet(Workbook workbook) {
        return workbook.getSheet(MOVES_SHEET_NAME);
    }

    public static void main(String[] args) throws IOException {
        File[] targets = {
                new File("src/main/resources/DCWorkbook.xlsx"),
                new File("src/main/resources/templates/DCWorkbook.xlsx"),
                new File("src/main/resources/DCWorkbookDM.xlsx")
        };
        for (File target : targets) {
            SpreadsheetRowHelper.ensureWorkbookClosed(target);
            try (FileInputStream in = new FileInputStream(target)) {
                Workbook workbook = new XSSFWorkbook(in);
                try {
                    prepareWorkbook(workbook);
                    writeWorkbook(workbook, target.toPath());
                } finally {
                    workbook.close();
                }
            }
            System.out.println("Updated " + target.getPath());
        }
    }

    private static void prepareWorkbook(Workbook workbook) {
        renameUpdatesTabIfPresent(workbook);
        removeQStreetFromCheckInLocations(workbook);

        Sheet validationSheet = workbook.getSheet(VALIDATION_SHEET_NAME);
        if (validationSheet == null) {
            validationSheet = workbook.createSheet(VALIDATION_SHEET_NAME);
        }

        int movedByCol = findOrCreateValidationColumn(validationSheet, "Move - Moved By (ap)");
        int locationCol = findOrCreateValidationColumn(validationSheet, "Move - Location (l)");
        int subLocationCol = findOrCreateValidationColumn(validationSheet, "Move - Sub-Location (sl)");

        populateValidationColumn(validationSheet, movedByCol, MOVED_BY_OPTIONS);
        populateValidationColumn(validationSheet, locationCol, LOCATION_OPTIONS);
        populateValidationColumn(validationSheet, subLocationCol, SUB_LOCATION_OPTIONS);

        setNamedRange(workbook, "MoveMovedBy", validationSheet, movedByCol, MOVED_BY_OPTIONS.size());
        setNamedRange(workbook, "MoveLocation", validationSheet, locationCol, LOCATION_OPTIONS.size());
        setNamedRange(workbook, "MoveSubLocation", validationSheet, subLocationCol, SUB_LOCATION_OPTIONS.size());

        Sheet movesSheet = workbook.getSheet(MOVES_SHEET_NAME);
        if (movesSheet == null) {
            movesSheet = workbook.createSheet(MOVES_SHEET_NAME);
        }
        int addIdx = workbook.getSheetIndex("New Intake - Add");
        if (addIdx >= 0 && workbook.getSheet("New Intake - Check-In") != null) {
            workbook.setSheetOrder("New Intake - Check-In", addIdx + 1);
        }
        int updatesIdx = workbook.getSheetIndex(UpdatesSheetHelper.UPDATES_SHEET_NAME);
        if (updatesIdx >= 0) {
            workbook.setSheetOrder(MOVES_SHEET_NAME, updatesIdx + 1);
        }

        populateMovesSheet(workbook, movesSheet);
    }

    private static void renameUpdatesTabIfPresent(Workbook workbook) {
        int legacyIdx = workbook.getSheetIndex("Updates");
        if (legacyIdx >= 0 && workbook.getSheet(UpdatesSheetHelper.UPDATES_SHEET_NAME) == null) {
            workbook.setSheetName(legacyIdx, UpdatesSheetHelper.UPDATES_SHEET_NAME);
        }
    }

    private static void removeQStreetFromCheckInLocations(Workbook workbook) {
        Sheet validationSheet = workbook.getSheet(VALIDATION_SHEET_NAME);
        if (validationSheet == null) {
            return;
        }
        Row header = validationSheet.getRow(0);
        if (header == null) {
            return;
        }
        int mrlCol = -1;
        for (Cell cell : header) {
            if ("Check-In - Move Location (mrl)".equals(WorkflowSupport.getCellValueAsString(cell).trim())) {
                mrlCol = cell.getColumnIndex();
                break;
            }
        }
        if (mrlCol < 0) {
            return;
        }
        List<String> filtered = new java.util.ArrayList<>();
        for (int r = 1; r <= validationSheet.getLastRowNum(); r++) {
            Row row = validationSheet.getRow(r);
            if (row == null) {
                continue;
            }
            String val = WorkflowSupport.getCellValueAsString(row.getCell(mrlCol)).trim();
            if (!val.isEmpty() && !"Q Street Shelter".equalsIgnoreCase(val)) {
                filtered.add(val);
            }
        }
        populateValidationColumn(validationSheet, mrlCol, filtered);
    }

    private static int findOrCreateValidationColumn(Sheet validationSheet, String headerName) {
        Row header = validationSheet.getRow(0);
        if (header == null) {
            header = validationSheet.createRow(0);
        }
        int lastCol = Math.max(0, (int) header.getLastCellNum());
        for (int c = 0; c < lastCol; c++) {
            if (headerName.equals(WorkflowSupport.getCellValueAsString(header.getCell(c)).trim())) {
                return c;
            }
        }
        Cell cell = header.createCell(lastCol);
        cell.setCellValue(headerName);
        return lastCol;
    }

    private static void populateValidationColumn(
            Sheet sheet, int columnIndex, List<String> values) {
        int maxRows = Math.max(sheet.getLastRowNum(), values.size());
        for (int r = 1; r <= maxRows; r++) {
            Row row = sheet.getRow(r);
            if (r <= values.size()) {
                if (row == null) {
                    row = sheet.createRow(r);
                }
                Cell cell = row.getCell(columnIndex);
                if (cell == null) {
                    cell = row.createCell(columnIndex);
                }
                cell.setCellValue(values.get(r - 1));
            } else if (row != null) {
                Cell cell = row.getCell(columnIndex);
                if (cell != null) {
                    row.removeCell(cell);
                }
            }
        }
        sheet.setColumnWidth(columnIndex, 32 * 256);
    }

    private static void setNamedRange(
            Workbook workbook, String name, Sheet sheet, int columnIndex, int itemCount) {
        String column = CellReference.convertNumToColString(columnIndex);
        Name namedRange = workbook.getName(name);
        if (namedRange == null) {
            namedRange = workbook.createName();
            namedRange.setNameName(name);
        }
        namedRange.setRefersToFormula("'" + sheet.getSheetName() + "'!$"
                + column + "$2:$" + column + "$" + (itemCount + 1));
    }

    private static void populateMovesSheet(Workbook workbook, Sheet movesSheet) {
        Row headerRow = movesSheet.getRow(0);
        if (headerRow == null) {
            headerRow = movesSheet.createRow(0);
        }
        Sheet updatesSheet = workbook.getSheet(UpdatesSheetHelper.UPDATES_SHEET_NAME);
        CellStyle requiredHeaderStyle = updatesSheet != null && updatesSheet.getRow(0) != null
                && updatesSheet.getRow(0).getCell(0) != null
                ? updatesSheet.getRow(0).getCell(0).getCellStyle()
                : null;
        CellStyle optionalHeaderStyle = null;
        if (requiredHeaderStyle != null) {
            optionalHeaderStyle = workbook.createCellStyle();
            optionalHeaderStyle.cloneStyleFrom(requiredHeaderStyle);
            Font blackFont = workbook.createFont();
            Font baseFont = workbook.getFontAt(requiredHeaderStyle.getFontIndex());
            blackFont.setFontName(baseFont.getFontName());
            blackFont.setFontHeightInPoints(baseFont.getFontHeightInPoints());
            blackFont.setBold(baseFont.getBold());
            blackFont.setColor(IndexedColors.BLACK.getIndex());
            optionalHeaderStyle.setFont(blackFont);
        }
        for (int c = 0; c < HEADERS.length; c++) {
            Cell cell = headerRow.getCell(c);
            if (cell == null) {
                cell = headerRow.createCell(c);
            }
            cell.setCellValue(HEADERS[c]);
            boolean isOptionalHeader = c == 2 || c == 6 || c == 7 || c == 8;
            CellStyle style = isOptionalHeader ? optionalHeaderStyle : requiredHeaderStyle;
            if (style != null) {
                cell.setCellStyle(style);
            }
        }
        if (movesSheet.getPaneInformation() == null) {
            movesSheet.createFreezePane(0, 1);
        }
        int[] widths = { 12, 34, 26, 22, 26, 30, 22, 36, 36 };
        for (int c = 0; c < widths.length; c++) {
            movesSheet.setColumnWidth(c, widths[c] * 256);
        }

        Sheet newAnimalSheet = workbook.getSheet("New Intake - Add");
        if (newAnimalSheet != null && newAnimalSheet.getRow(1) != null) {
            Cell dateTemplate = newAnimalSheet.getRow(1).getCell(9);
            if (dateTemplate != null) {
                movesSheet.setDefaultColumnStyle(3, dateTemplate.getCellStyle());
            }
        }

        if (movesSheet instanceof XSSFSheet xssfMoves
                && xssfMoves.getCTWorksheet().isSetDataValidations()) {
            xssfMoves.getCTWorksheet().unsetDataValidations();
        }
        addTextRequiredValidation(movesSheet, 0);
        addTextRequiredValidation(movesSheet, 1);
        addDateValidation(movesSheet, 3);
        addListValidation(movesSheet, 4, "MoveMovedBy");
        addListValidation(movesSheet, 5, "MoveLocation");
        addListValidation(movesSheet, 6, "MoveSubLocation");
        removeFormattingOnlyRows(movesSheet);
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
                if (cellType == CellType.STRING && !cell.getStringCellValue().trim().isEmpty()) {
                    hasValues = true;
                    break;
                } else if (cellType != CellType.STRING
                        && cellType != CellType.BLANK
                        && cellType != CellType._NONE) {
                    hasValues = true;
                    break;
                }
            }
            if (!hasValues) {
                sheet.removeRow(row);
            }
        }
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
                DataValidationConstraint.OperatorType.BETWEEN,
                "1",
                "=TODAY()",
                "MM/dd/yyyy");
        DataValidation validation = helper.createValidation(
                constraint, new CellRangeAddressList(1, VALIDATION_ROWS, columnIndex, columnIndex));
        validation.setEmptyCellAllowed(false);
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
