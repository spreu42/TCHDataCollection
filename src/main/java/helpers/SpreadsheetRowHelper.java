package helpers;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;

import java.io.File;
import java.io.IOException;
import java.io.OutputStream;
import java.nio.file.AtomicMoveNotSupportedException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.util.function.IntConsumer;
import java.util.function.IntPredicate;

public final class SpreadsheetRowHelper {
    private SpreadsheetRowHelper() {
    }

    public static void processRows(
            Sheet sheet,
            Workbook workbook,
            File workbookFile,
            IntPredicate hasData,
            IntConsumer processRow,
            Runnable recoverAfterFailure) throws IOException {
        processRows(
                sheet,
                workbook,
                workbookFile,
                hasData,
                processRow,
                recoverAfterFailure,
                rowIndex -> false);
    }

    public static void processRows(
            Sheet sheet,
            Workbook workbook,
            File workbookFile,
            IntPredicate hasData,
            IntConsumer processRow,
            Runnable recoverAfterFailure,
            IntPredicate retainRowAfterSuccess) throws IOException {
        if (compactRows(sheet)) {
            saveWorkbook(workbook, workbookFile.toPath());
        }

        int rowIndex = 1;
        while (rowIndex <= sheet.getLastRowNum()) {
            Row row = sheet.getRow(rowIndex);
            if (row == null || !hasData.test(rowIndex)) {
                rowIndex++;
                continue;
            }

            try {
                System.out.println("[Debug] Processing " + sheet.getSheetName()
                        + " row " + (rowIndex + 1) + "...");
                processRow.accept(rowIndex);
                System.out.println("[Debug] Completed " + sheet.getSheetName()
                        + " row " + (rowIndex + 1) + ".");
            } catch (RuntimeException failure) {
                System.err.println(
                        "[Workflow failure] " + sheet.getSheetName() + " row " + (rowIndex + 1)
                                + " was left on the worksheet; continuing. Check the site before retrying "
                                + "if submission status is uncertain. " + failure.getMessage());
                failure.printStackTrace(System.err);
                try {
                    recoverAfterFailure.run();
                } catch (RuntimeException recoveryFailure) {
                    recoveryFailure.addSuppressed(failure);
                    throw new IllegalStateException(
                            "Could not recover after " + sheet.getSheetName() + " row "
                                    + (rowIndex + 1) + " failed.",
                            recoveryFailure);
                }
                rowIndex++;
                continue;
            }

            if (retainRowAfterSuccess.test(rowIndex)) {
                saveWorkbook(workbook, workbookFile.toPath());
                rowIndex++;
                continue;
            }

            deleteRow(sheet, rowIndex);
            saveWorkbook(workbook, workbookFile.toPath());
        }
    }

    private static boolean compactRows(Sheet sheet) {
        int destinationRowIndex = 1;
        int sourceRowIndex = 1;
        int lastRowIndex = sheet.getLastRowNum();
        boolean compacted = false;

        while (sourceRowIndex <= lastRowIndex) {
            if (isBlankRow(sheet.getRow(sourceRowIndex))) {
                sourceRowIndex++;
                continue;
            }

            if (sourceRowIndex > destinationRowIndex) {
                int rowsToMove = sourceRowIndex - destinationRowIndex;
                sheet.shiftRows(sourceRowIndex, lastRowIndex, -rowsToMove);
                lastRowIndex = sheet.getLastRowNum();
                sourceRowIndex = destinationRowIndex;
                compacted = true;
            }

            destinationRowIndex++;
            sourceRowIndex++;
        }

        return compacted;
    }

    private static boolean isBlankRow(Row row) {
        if (row == null) {
            return true;
        }

        for (Cell cell : row) {
            CellType cellType = cell.getCellType();
            if (cellType == CellType.STRING) {
                if (!cell.getStringCellValue().trim().isEmpty()) {
                    return false;
                }
            } else if (cellType != CellType.BLANK && cellType != CellType._NONE) {
                return false;
            }
        }
        return true;
    }

    public static void ensureWorkbookClosed(File workbookFile) {
        File lockFile = new File(
                workbookFile.getParentFile(), "~$" + workbookFile.getName());
        if (lockFile.exists()) {
            throw new IllegalStateException(
                        "Close " + workbookFile.getName()
                                + " in Excel before running this program so completed rows can be saved. "
                            + "If Excel is closed and this lock file is stale, verify that first.");
        }
    }

    public static void saveWorkbookNow(Workbook workbook, File workbookFile) throws IOException {
        saveWorkbook(workbook, workbookFile.toPath());
    }

    private static void deleteRow(Sheet sheet, int rowIndex) {
        int lastRowIndex = sheet.getLastRowNum();
        if (rowIndex < lastRowIndex) {
            sheet.shiftRows(rowIndex + 1, lastRowIndex, -1);
        } else {
            Row row = sheet.getRow(rowIndex);
            if (row != null) {
                sheet.removeRow(row);
            }
        }
    }

    private static void saveWorkbook(Workbook workbook, Path workbookPath) throws IOException {
        Path absolutePath = workbookPath.toAbsolutePath();
        Path temporaryPath = Files.createTempFile(
                absolutePath.getParent(), absolutePath.getFileName().toString(), ".tmp");
        try {
            try (OutputStream output = Files.newOutputStream(temporaryPath)) {
                workbook.write(output);
            }
            try {
                Files.move(temporaryPath, absolutePath,
                        StandardCopyOption.ATOMIC_MOVE, StandardCopyOption.REPLACE_EXISTING);
            } catch (AtomicMoveNotSupportedException e) {
                Files.move(temporaryPath, absolutePath, StandardCopyOption.REPLACE_EXISTING);
            }
        } finally {
            Files.deleteIfExists(temporaryPath);
        }
    }
}
