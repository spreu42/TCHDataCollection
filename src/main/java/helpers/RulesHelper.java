package helpers;

import java.io.PrintStream;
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
            // Create a fresh Needed test on Check-In rather than relying on history, so returning
            // cats are tested again. Use DOB for young kittens; without DOB, use two weeks.
            new Rule(
                    COMBO_DIAGNOSTIC_TEST,
                    "Through 9 weeks: DOB + 9 weeks; older or no DOB: Check-In + 14 days.",
                    "A date entered on the Diagnostics sheet replaces the calculated date.",
                    "Applied to Check-Ins; same-run Given rows suppress auto-Needed."),
            // Schedule the combined surgery/microchip procedure using the same age-based dates
            // for new cats, unless staff are entering the component procedures separately.
            new Rule(
                    COMBINED_SPAY_NEUTER_MICROCHIP_PROCEDURE,
                    "New cats: through 9 weeks DOB + 9 weeks; older or no DOB: Check-In + 14 days.",
                    "Medical Procedure date overrides; separate component rows suppress it.",
                    "Production enabled; demo label pending."),
            // Schedule a kitten's first RCP at six weeks; adults and cats without DOB need
            // an initial adult RCP two weeks after Check-In so they are not missed.
            new Rule(
                    "First RCP vaccination",
                    "New cats under 6 months: RCP - kitten A at DOB + 6 weeks; otherwise RCP - adult initial at Check-In + 14 days.",
                    "A date entered on Vaccinations replaces the calculated date; Given suppresses it.",
                    "Production enabled; demo vaccine labels/mappings are placeholders."),
            // Use the current date when a status is supplied without a date so the status change
            // is not left undated; preserve a spreadsheet date when staff provide one.
            new Rule(
                    "Status Change Date",
                    "Use the current date when a status is entered, except Awaiting Medical Clearance.",
                    "A date entered on New Intake - Add takes precedence.",
                    "Applied in demo and production; the UI excludes Awaiting Medical Clearance."),
            new Rule(
                    "TNR Release Date",
                    "Date Released is one day after the matching Check-In date.",
                    "A manually entered date is accepted only when it matches the rule.",
                    "Applied to Release Info in the production TNR workflow."),
            // Carry the stated surrender/return reason into the check-in record when no separate
            // general comment is supplied, so the reason is not lost from the medical history.
            new Rule(
                    "Check-In General Comments",
                    "Copy Return Reason exactly when General Comments is blank.",
                    "A nonblank General Comments value takes precedence.",
                    "Applied in demo and production Check-In workflows."),
            // Identify the data-collection process when no staff name is given, while retaining
            // an explicitly entered name for attribution.
            new Rule(
                    "Checked-In By",
                    "Use Data Collection when the field is blank.",
                    "A name entered on New Intake - Check-In takes precedence.",
                    "Applied in demo and production Check-In workflows."),
            // Validate existing records before entering medical or check-in data, so a similarly
            // named cat outside the active shelter/foster population is not changed accidentally.
            new Rule(
                    "Existing Cat Location",
                    "Before other workflows update a cat, require an approved current/last location.",
                    "Check-In may accept With Adopter only for a valid returned-cat move.",
                    "Applied to existing-cat workflows; not applied when adding a New Animal."),
            // Returned cats already have an iShelter record and need Check-In and a new Combo
            // diagnostic only; require a valid destination and room before processing the return.
            new Rule(
                    "Returned Cat Check-In",
                    "Use Check-In for existing cats whose Current/Last Location is With Adopter.",
                    "Move Requested, an approved destination, and a room are required.",
                    "No New Animal entry, surgery/microchip procedure, or automatic vaccination."),
            // Preserve placeholder names as aliases when an existing cat is renamed, and update
            // the remaining workbook assignments so later medical records reach the same cat.
            new Rule(
                    "Existing Cat Updates",
                    "Blank fields leave profile values unchanged; entered fields update the existing cat.",
                    "A new name preserves the current name in Aliases and increments on collision.",
                    "Available in demo and production through the Updates sheet.")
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

    public static void main(String[] args) {
        if (args.length > 0 && !"--list".equals(args[0])) {
            throw new IllegalArgumentException("Usage: helpers.RulesHelper [--list]");
        }
        printRules(System.out);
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
