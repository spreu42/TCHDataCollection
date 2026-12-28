package helpers;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.File;
import java.io.FileInputStream;
import java.io.IOException;
import java.io.OutputStream;
import java.io.PrintStream;
import java.nio.file.AtomicMoveNotSupportedException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.time.LocalDate;
import java.util.Arrays;
import java.util.Collections;
import java.util.List;

public final class RulesHelper {
    public static final String COMBO_DIAGNOSTIC_TEST = "Combo (FIV & FeLV) test";
    public static final String COMBINED_SPAY_NEUTER_MICROCHIP_PROCEDURE =
            "Spaying/Neutering/Microchip Insertion";
    public static final String INDIVIDUAL_MICROCHIP_PROCEDURE = "Microchip insertion";
    public static final String INDIVIDUAL_SPAY_NEUTER_PROCEDURE = "Spaying/Neutering";

    private static final String DEFAULT_CHECKED_IN_BY = "Data Collection";
    private static final String STATUS_WITHOUT_CHANGE_DATE = "Awaiting Medical Clearance";
    private static final String RETURNED_CAT_LOCATION = "With Adopter";
    public static final String TNR_FIRST_VACCINE = "RCP - 1 year";
    private static final String KITTEN_FIRST_VACCINE = "RCP - kitten A";
    private static final String ADULT_FIRST_VACCINE = "RCP - adult initial";
    // Restrict existing-cat updates to active shelter or foster placements, helping prevent
    // similarly named or renamed records outside the shelter from receiving new entries.
    private static final List<String> APPROVED_EXISTING_CAT_LOCATIONS =
            Collections.unmodifiableList(Arrays.asList(
                    "\"O\" Street Shelter",
                    "Foster a Feline Friend",
                    "Foster Home",
                    "Long-Term Foster",
                    "Short-Term Foster"));

    private static final List<Rule> RULES = Collections.unmodifiableList(Arrays.asList(
            new Rule(
                    COMBO_DIAGNOSTIC_TEST,
                    "Shelter: 4+ months or unknown DOB = Check-In; <= 9 weeks = DOB + 9 weeks; > 9 weeks to < 4 months = Check-In + 14 days.",
                    "A date entered on the Diagnostics sheet replaces the calculated date.",
                    "Applied to shelter Check-Ins; same-run Given rows suppress auto-Needed."),
            new Rule(
                    COMBINED_SPAY_NEUTER_MICROCHIP_PROCEDURE,
                    "Shelter: 4+ months or unknown DOB = Check-In; <= 9 weeks = DOB + 9 weeks; > 9 weeks to < 4 months = Check-In + 14 days. TNR: <= 9 weeks = DOB + 9 weeks; older/unknown = Check-In + 14 days.",
                    "Medical Procedure date overrides; separate component rows suppress it.",
                    "Production enabled; demo label pending."),
            new Rule(
                    "First RCP vaccination",
                    "Shelter: under 6 months = RCP - kitten A at DOB + 6 weeks; 6+ months/unknown = RCP - adult initial at Check-In + 14 days. TNR: RCP - 1 year.",
                    "A date entered on Vaccinations replaces the calculated date; Given suppresses it.",
                    "Production enabled; demo vaccine labels/mappings are placeholders."),
            new Rule(
                    "Status Change Date",
                    "Use the current date when a status is entered, except Awaiting Medical Clearance.",
                    "A date entered on New Intake - Add takes precedence.",
                    "Applied in demo and production; the UI excludes Awaiting Medical Clearance."),
            new Rule(
                    "TNR Placeholder Overwrite",
                    "In TNR New Intake - Add, overwrite/reset existing Placeholder* cats (regardless of location) before creating new cats.",
                    "All profile fields/checkboxes are reset to match the row; Placeholder... is not kept in Aliases.",
                    "Applied in TNR New Intake - Add only."),
            new Rule(
                    "TNR Check-In Halt on Failure",
                    "If any New Intake - Check-In row fails in TNR, halt all remaining steps.",
                    "No override; prevents Release Info from running before a failed Check-In.",
                    "Applied in production TNR workflow."),
            new Rule(
                    "New Cat Microchip & TNR Tag Warnings",
                    "Warn at end of run if microchip < 15 digits, or (TNR only) if tag number != '(Vet) (YY) (# year vax)' e.g. 'Vondra 26 - 1 year vax'.",
                    "Entered values are still submitted; warnings print in the terminal.",
                    "Microchip check in Shelter & TNR; tag format check in TNR only."),
            new Rule(
                    "TNR Release Date",
                    "Date Released is one day after the matching Check-In date.",
                    "A manually entered date is accepted only when it matches the rule.",
                    "Applied to Release Info in the production TNR workflow."),
            new Rule(
                    "Check-In General Comments",
                    "Copy Return Reason exactly when General Comments is blank.",
                    "A nonblank General Comments value takes precedence.",
                    "Applied in demo and production Check-In workflows."),
            new Rule(
                    "Checked-In By",
                    "Use Data Collection when the field is blank.",
                    "A name entered on New Intake - Check-In takes precedence.",
                    "Applied in demo and production Check-In workflows."),
            new Rule(
                    "Existing Cat Location",
                    "Before other workflows update a cat, require an approved current/last location.",
                    "Check-In may accept With Adopter only for a valid returned-cat move.",
                    "Applied to existing-cat workflows; not applied when adding a New Animal."),
            new Rule(
                    "Returned Cat Check-In",
                    "Use Check-In for existing cats whose Current/Last Location is With Adopter, and ensure rtta is unchecked on their profile.",
                    "Move Requested, an approved destination, and a room are required.",
                    "No New Animal entry, surgery/microchip procedure, or automatic vaccination."),
            new Rule(
                    "Existing Cat Updates",
                    "Blank fields leave profile values unchanged; entered fields update the existing cat.",
                    "A new name preserves the current name in Aliases and increments on collision.",
                    "Available in demo and production through the Existing Cat Updates sheet."),
            new Rule(
                    "Existing Cat Moves",
                    "Runs after Existing Cat Updates; supports single or semicolon-separated mass moves for any active location except With Adopter or None.",
                    "Date Moved cannot be in the future (same for Check-In); Moved By defaults to Data Collection; Sub-Location required for \"O\" Street Shelter.",
                    "Available in demo and production through Existing Cat Moves; no auto medical rules.")
    ));

    private RulesHelper() {
    }

    /**
     * Applies the shared age-based date rule used for new-cat Needed medical entries.
     * A spreadsheet date overrides the calculation. Cats checked in on or before their
     * ninth-week birthday are due on that birthday; older cats and cats with unknown DOB
     * are due two weeks after Check-In.
     */
    public static LocalDate newCatNeededDate(
            LocalDate dateOfBirth, LocalDate checkInDate, LocalDate spreadsheetOverride) {
        return newCatNeededDate(dateOfBirth, checkInDate, spreadsheetOverride, false);
    }

    /**
     * Applies the age-based date rule used for new-cat Needed medical entries.
     * A spreadsheet date overrides the calculation. In the shelter workflow, cats 4 months
     * or older (or with unknown DOB) are due on Check-In; younger kittens follow the
     * ninth-week birthday / two-week Check-In rule.
     */
    public static LocalDate newCatNeededDate(
            LocalDate dateOfBirth,
            LocalDate checkInDate,
            LocalDate spreadsheetOverride,
            boolean isShelterWorkflow) {
        if (spreadsheetOverride != null) {
            return spreadsheetOverride;
        }
        if (checkInDate == null) {
            throw new IllegalArgumentException(
                    "A Check-In date is required to calculate the Combo (FIV & FeLV) Needed date.");
        }
        if (dateOfBirth == null) {
            return isShelterWorkflow ? checkInDate : checkInDate.plusWeeks(2);
        }
        if (dateOfBirth.isAfter(checkInDate)) {
            throw new IllegalArgumentException(
                    "The cat's date of birth cannot be after the Check-In date.");
        }
        if (isShelterWorkflow && !checkInDate.isBefore(dateOfBirth.plusMonths(4))) {
            return checkInDate;
        }

        LocalDate ninthWeekBirthday = dateOfBirth.plusWeeks(9);
        return checkInDate.isAfter(ninthWeekBirthday)
                ? checkInDate.plusWeeks(2)
                : ninthWeekBirthday;
    }

    /**
     * Schedules a new cat's first vaccine. Known cats under six months are due at six weeks
     * from DOB, even if that date has passed; cats six months or older and cats with unknown
     * DOB are due two weeks after Check-In.
     */
    public static LocalDate firstVaccinationNeededDate(
            LocalDate dateOfBirth, LocalDate checkInDate, LocalDate spreadsheetOverride) {
        if (spreadsheetOverride != null) {
            return spreadsheetOverride;
        }
        if (checkInDate == null) {
            throw new IllegalArgumentException(
                    "A Check-In date is required to calculate the first vaccination Needed date.");
        }
        if (dateOfBirth == null || !checkInDate.isBefore(dateOfBirth.plusMonths(6))) {
            return checkInDate.plusWeeks(2);
        }
        if (dateOfBirth.isAfter(checkInDate)) {
            throw new IllegalArgumentException(
                    "The cat's date of birth cannot be after the Check-In date.");
        }
        return dateOfBirth.plusWeeks(6);
    }

    public static String firstVaccinationType(LocalDate dateOfBirth, LocalDate checkInDate) {
        if (dateOfBirth == null || checkInDate == null
                || !checkInDate.isBefore(dateOfBirth.plusMonths(6))) {
            return ADULT_FIRST_VACCINE;
        }
        return KITTEN_FIRST_VACCINE;
    }

    /**
     * The site does not allow a status-change date for Awaiting Medical Clearance; the
     * automation must omit that field for this status even when a spreadsheet date is present.
     */
    public static boolean shouldEnterStatusChangeDate(String catStatus) {
        return !isBlank(catStatus)
                && !STATUS_WITHOUT_CHANGE_DATE.equalsIgnoreCase(catStatus.trim());
    }

    /**
     * Uses the spreadsheet status date when provided; otherwise defaults to the current date,
     * ensuring that a supplied status change is not left without a date.
     */
    public static LocalDate statusChangeDate(LocalDate spreadsheetDate, LocalDate currentDate) {
        if (spreadsheetDate != null) {
            return spreadsheetDate;
        }
        if (currentDate == null) {
            throw new IllegalArgumentException(
                    "A current date is required when the spreadsheet status date is blank.");
        }
        return currentDate;
    }

    /**
     * Uses the explicit Check-In General Comments when nonblank; otherwise copies Return Reason
     * without modifying its text, so the reason remains available in the check-in record.
     */
    public static String checkInGeneralComments(String generalComments, String returnReason) {
        return isBlank(generalComments) ? valueOrEmpty(returnReason) : generalComments;
    }

    /**
     * Uses the spreadsheet name when present, otherwise identifies the data-collection process
     * as the person who entered the check-in.
     */
    public static String checkedInBy(String spreadsheetValue) {
        return isBlank(spreadsheetValue) ? DEFAULT_CHECKED_IN_BY : spreadsheetValue.trim();
    }

    public static boolean isApprovedExistingCatLocation(String location) {
        if (isBlank(location)) {
            return false;
        }
        String normalizedLocation = location.trim();
        return APPROVED_EXISTING_CAT_LOCATIONS.stream()
                .anyMatch(approvedLocation -> approvedLocation.equalsIgnoreCase(normalizedLocation));
    }

    public static List<String> getApprovedExistingCatLocations() {
        return APPROVED_EXISTING_CAT_LOCATIONS;
    }

    public static boolean isReturnedCatLocation(String location) {
        return !isBlank(location)
                && RETURNED_CAT_LOCATION.equalsIgnoreCase(location.trim());
    }

    public static void validateReturnedCatPlacement(
            String currentLocation,
            String moveRequested,
            String destinationLocation,
            String destinationRoom,
            String sourceCell) {
        if (!isReturnedCatLocation(currentLocation)) {
            return;
        }
        String normalizedMove = valueOrEmpty(moveRequested).trim();
        if (!"Y".equalsIgnoreCase(normalizedMove)
                && !"Yes".equalsIgnoreCase(normalizedMove)) {
            throw new IllegalArgumentException(
                    "Returned cat from " + sourceCell + " must have Move Requested set to Yes.");
        }
        if (!isApprovedExistingCatLocation(destinationLocation)) {
            throw new IllegalArgumentException(
                    "Returned cat from " + sourceCell + " must be assigned to an approved destination. "
                            + "Approved locations: " + getApprovedExistingCatLocations());
        }
        if (isBlank(destinationRoom)) {
            throw new IllegalArgumentException(
                    "Returned cat from " + sourceCell + " must have a destination room assigned.");
        }
    }

    public static List<Rule> getRules() {
        return RULES;
    }

    public static void printRules(PrintStream output) {
        String[] headers = { "RULE", "DEFAULT / WHEN IT APPLIES", "SPREADSHEET OVERRIDE", "STATUS" };
        int[] widths = new int[headers.length];
        for (int i = 0; i < headers.length; i++) {
            widths[i] = headers[i].length();
        }
        for (Rule rule : RULES) {
            String[] values = rule.asColumns();
            for (int i = 0; i < values.length; i++) {
                widths[i] = Math.max(widths[i], values[i].length());
            }
        }

        printSeparator(output, widths);
        printRow(output, headers, widths);
        printSeparator(output, widths);
        for (Rule rule : RULES) {
            printRow(output, rule.asColumns(), widths);
        }
        printSeparator(output, widths);
    }

    public static void main(String[] args) throws IOException {
        if (args.length > 0 && "--sync-workbooks".equals(args[0])) {
            syncRulesTabInWorkbooks();
            return;
        }
        if (args.length > 0 && !"--list".equals(args[0])) {
            throw new IllegalArgumentException(
                    "Usage: helpers.RulesHelper [--list | --sync-workbooks]");
        }
        printRules(System.out);
    }

    private static void syncRulesTabInWorkbooks() throws IOException {
        File[] targets = {
                new File("src/main/resources/DCWorkbook.xlsx"),
                new File("src/main/resources/templates/DCWorkbook.xlsx"),
                new File("src/main/resources/DCWorkbookDM.xlsx"),
                new File("src/main/resources/TNRWorkbook.xlsx"),
                new File("src/main/resources/templates/TNRWorkbook.xlsx"),
                new File("src/main/resources/TNRWorkbookDM.xlsx")
        };
        for (File target : targets) {
            SpreadsheetRowHelper.ensureWorkbookClosed(target);
            try (FileInputStream in = new FileInputStream(target);
                    Workbook workbook = new XSSFWorkbook(in)) {
                writeRulesSheet(workbook);
                writeWorkbook(workbook, target.toPath());
            }
            System.out.println("Updated Rules tab in " + target.getPath());
        }
    }

    private static void writeRulesSheet(Workbook workbook) {
        int instructionsIdx = workbook.getSheetIndex("Instructions");
        if (instructionsIdx >= 0 && workbook.getSheet("Rules") == null) {
            workbook.setSheetName(instructionsIdx, "Rules");
        }
        Sheet rulesSheet = workbook.getSheet("Rules");
        if (rulesSheet == null) {
            rulesSheet = workbook.createSheet("Rules");
            workbook.setSheetOrder("Rules", 0);
        }
        for (int r = rulesSheet.getLastRowNum(); r >= 0; r--) {
            Row existing = rulesSheet.getRow(r);
            if (existing != null) {
                rulesSheet.removeRow(existing);
            }
        }

        CellStyle headerStyle = workbook.createCellStyle();
        Font headerFont = workbook.createFont();
        headerFont.setBold(true);
        headerStyle.setFont(headerFont);
        headerStyle.setWrapText(true);

        CellStyle bodyStyle = workbook.createCellStyle();
        bodyStyle.setWrapText(true);

        String[] headers = { "Rule", "Default / When It Applies", "Spreadsheet Override", "Status" };
        Row headerRow = rulesSheet.createRow(0);
        for (int c = 0; c < headers.length; c++) {
            Cell cell = headerRow.createCell(c);
            cell.setCellValue(headers[c]);
            cell.setCellStyle(headerStyle);
        }

        for (int i = 0; i < RULES.size(); i++) {
            Row row = rulesSheet.createRow(i + 1);
            String[] cols = RULES.get(i).asColumns();
            for (int c = 0; c < cols.length; c++) {
                Cell cell = row.createCell(c);
                cell.setCellValue(cols[c]);
                cell.setCellStyle(bodyStyle);
            }
        }

        rulesSheet.createFreezePane(0, 1);
        int[] widths = { 34, 60, 48, 46 };
        for (int c = 0; c < widths.length; c++) {
            rulesSheet.setColumnWidth(c, widths[c] * 256);
        }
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

    private static boolean isBlank(String value) {
        return value == null || value.trim().isEmpty();
    }

    private static String valueOrEmpty(String value) {
        return value == null ? "" : value;
    }

    private static void printSeparator(PrintStream output, int[] widths) {
        for (int width : widths) {
            output.print("+-");
            for (int i = 0; i < width; i++) {
                output.print('-');
            }
            output.print('-');
        }
        output.println('+');
    }

    private static void printRow(PrintStream output, String[] values, int[] widths) {
        for (int i = 0; i < values.length; i++) {
            output.printf("| %-"
                    + widths[i]
                    + "s ", values[i]);
        }
        output.println("|");
    }

    public static final class Rule {
        private final String name;
        private final String defaultBehavior;
        private final String spreadsheetOverride;
        private final String status;

        private Rule(
                String name, String defaultBehavior, String spreadsheetOverride, String status) {
            this.name = name;
            this.defaultBehavior = defaultBehavior;
            this.spreadsheetOverride = spreadsheetOverride;
            this.status = status;
        }

        public String getName() {
            return name;
        }

        public String getDefaultBehavior() {
            return defaultBehavior;
        }

        public String getSpreadsheetOverride() {
            return spreadsheetOverride;
        }

        public String getStatus() {
            return status;
        }

        private String[] asColumns() {
            return new String[] { name, defaultBehavior, spreadsheetOverride, status };
        }
    }
}
