# TCH Data Collection

This tool transfers animal and medical information from the DCWorkbook
spreadsheet to iShelters.

## User instructions

These are the steps the finished, everyday-use setup is intended to have:

1. Open the **DCWorkbook** spreadsheet on the Desktop.
2. Fill in the information for the animal(s). Check your entries before running
   the tool.
3. Click the **TCH Data Collection** button on the Desktop to send the
   information to iShelters.
4. Wait for the process to finish before closing the browser.

**Important:** The Desktop spreadsheet and run button are not connected to the
program yet. The demo and production launchers read separate workbook copies
from `src/main/resources` and must be started using the developer instructions
below.

## Tech setup and current run instructions

### Requirements

- Java
- Maven
- Google Chrome

### Set up credentials

The program requires the iShelters username and password in local environment
variables. It does not read credentials from the spreadsheet.

In Command Prompt, set the variables in the same window that will run the
program:

```cmd
set TCH_USER=your-username
set TCH_PASSWORD=your-password
```

Keep credentials private and do not commit them to the repository. The program
stops with an error if either variable is missing or blank.

### Run the demo program

Run `launchers.StandardShelterMaintDM.main` from an IDE, with the working directory set to the
project root. The program reads `src/main/resources/DCWorkbookDM.xlsx` and signs
into the iShelters demo/test site at
`https://ishelter.demoshelters.com/login.php`.

### Run the production program

Run `launchers.StandardShelterMaint.main` from an IDE, with the working directory set to the
project root. It reads `src/main/resources/DCWorkbook.xlsx` and signs into
production at `https://ishelter.ishelters.com/`.
Run `launchers.TNRMaintDM.main` for the TNR demo workflow or
`launchers.TNRMaint.main` for production. These launchers are both in the
`launchers` package. Production TNR intake applies TNR-specific defaults and
Check-In fields; the demo launcher continues to use the demo workbook schema.
The TNR launchers use `src/main/resources/TNRWorkbookDM.xlsx` and
`src/main/resources/TNRWorkbook.xlsx`, respectively. These were cloned from
the standard DC workbooks and can be customized independently.
In production TNR New Animal rows, blank Animal Type, Status, and Ear-tipped
values default to `Feral`, `Released Feral`, and checked; explicit spreadsheet
values override those defaults. Ear-tipped is immediately after Birthday, and
the workflow resolves the fields after Birthday by their header names. On TNR
Check-In, blank Type of Check-In and SAC Status default to `TNR` and
`Stray/at large`. Fee, Colony Address, Colony City, Colony Region, and Colony
Postal Code follow SAC Status and precede General Comments in both TNR
workbooks. The Fee field accepts free text from the receipt, including an
`Other` description and amount; the five fields are sent to their corresponding
site fields. The obsolete column-26 data was removed from all four Check-In
sheets.
In the TNR workflow, a blank Colony caretaker checkbox on an Add New Person row
defaults to checked; an explicit `No` remains unchecked. Both TNR launchers run
these workflows in order: Add New Person, Add Colony, New Intake - Add,
New Intake - Check-In, Release Info, Medical Procedure, Medical Check-Up,
Vaccinations, and Prescriptions. They do not process Updates or Diagnostics rows.
The TNR `Release Info` sheet supports multi-cat rows and defaults SAC Status to
`Returned to field`. Date Released is set to one day after the matching Check-In
date; if a matching Check-In row is present, an entered date must agree with
that rule. Release rows run after Check-In so the animals have a Check-In record
before their Release History is created. Production uses the supplied 620-option
Release Area snapshot and four SAC outcomes.
The TNR `Add Colony` sheet has `Release Area`, `Address, Business and/or
Caretaker Name`, `Workflow Notes`, and `Verified New Colony` columns. In
production, `Verified New Colony` has a Yes/No dropdown: `Yes` skips duplicate
matching and proceeds directly to creation; blank or `No` compares the entered
name and description against existing areas. Likely matches are reused and
recorded in Workflow Notes, while ambiguous matches are retained for manual
review. If iShelters presents a similar-name prompt during creation, the workflow
continues through it. Newly added and reused area names are included in the
hidden Release Validation list. The demo workbook has matching Add Colony and
Release Info tabs but no data-validation rules; enter values directly, including
Yes or No for Verified New Colony.
The production TNR Medical Procedure sheet provides a Procedure Type dropdown,
including `Spay - Pregnant` and `Neuter Cryptorchid`. The demo procedure workflow
also supports these site options when entered manually.
The production New Animal workflow does not submit Species or Code because
those fields are absent from its form; the spreadsheet columns remain in place
to keep the demo and production intake layouts aligned. The production
workbook's `Data Validation` sheet contains the supplied New Animal,
Check-In, Medical Procedure, Medical Check-Up, Prescriptions, Vaccinations,
and Diagnostics dropdown options, including the 242 production medication
choices and per-Test Diagnostic result choices.
For production vaccinations, the workbook's single Vaccine Type value maps to
the corresponding checkbox on the site.
The Diagnostics sheet (Cat Name, Needed or Given?, Date, Test, Result, Vet, Vet
Clinic, General Comments, Hidden Comments) opens the Diagnostic Test History
from the animal's profile. A `Given` row updates the matching `Needed` entry
(same Test with a Date Needed) when one exists; otherwise a new record is added.
For every animal on the Check-In sheet, a Needed `Combo (FIV & FeLV) test` row
is generated unless that test is already marked Given on the Diagnostics sheet
for this run. A DOB from a matching New Animal row is used when available; cats
checked in on or before their ninth-week birthday are due on that birthday,
while older cats are due two weeks after Check-In. If DOB is unavailable, the
default is two weeks after Check-In. A date already entered on a matching
Needed Diagnostics row is preserved.
For New Animal rows in production, a Needed `Spaying/Neutering/Microchip
Insertion` procedure and first RCP vaccination are generated using the shared
date rules. Entering either `Microchip insertion` or `Spaying/Neutering`
individually suppresses the combined procedure row. The first vaccine is
`RCP - kitten A` for cats under six months and `RCP - adult initial` otherwise.
Manual dates override calculated dates, and matching Performed/Given rows
suppress generated entries. These two automatic rules are production-only
until the demo workbook's procedure and vaccine mappings are defined.
When Quick Search assigns a different name to a new cat, matching animal-name
assignments in the other workflow sheets are replaced before those workflows
run. This includes semicolon-separated Check-In names and the optional litter
mother; free-text comments and New Animal rows are not changed. Duplicate
requested names on New Intake - Add are rejected because their downstream
assignments cannot be safely distinguished.
When a matching Needed procedure, diagnostic test, or vaccination exists, a
Performed/Given row updates it; if none exists, the workflow adds a new record.
The Result dropdown depends on the selected Test; its supplied choices are
captured as dependent lists in the Data Validation tab. Tests marked `NA` have
no result choices. The demo version (`DiagnosticsWorkflowDM`) is untested.
The `Updates` sheet applies nonblank fields to existing cats after New Animal
entries and Check-In are processed, and before medical-history rows. This lets
returned cats be checked in before their profiles are updated. Its columns
are Current Name, New Name, Primary Breed, Status, Gender, Primary Color,
Status Change Date, Ready to be Adopted, and Display on the Web. Blank update
cells leave profile values unchanged. A rename appends the previous name to
Aliases using `; `, increments the requested name if Quick Search finds a
collision, and replaces that cat's old name in remaining workflow assignments.
Dropdowns and date validation are included in both standard workbook templates;
the TNR demo workbook intentionally has no data-validation rules.
The `Add New Person` sheet submits First Name, Middle Name, Last Name, Nickname,
Additional Names, County, optional person types, Gender, Housing Status, Heard
About Us From, contact and address details, Banned and Birthday dates, and
General, Hidden, Housing, and Banned Comments. First Name and Last Name are
required; the production sheet includes dropdown/date validation, while the
demo sheet has the same columns without validations. The person workflow runs
before New Animal and Check-In, so newly added people are available to those
workflows. It proceeds through the existing-person prompt by clicking Continue,
then waits for the final submission to complete before clearing the row.

Demo workflows are under `src/main/java/demo/` and end in `DM`; production
workflows with their original class names are under `src/main/java/prod/`.
Both use the shared utilities under `src/main/java/helpers/`, including
`WorkflowSupport`.

The initial weigh-day workflow is under `src/main/java/weighday/` (Java package
`weighday`). Set `USER_PROD` and `PASS_PROD`, then run
`weighday.WeighDayWorkflow` with no arguments (or `--roster`) to refresh the
existing `BlueQGreenWD.xlsx` and `PurpleWD.xlsx` workbooks in that folder. It
reads the Active Animals By Location table and includes cats at
`"O" Street Shelter`. Cats whose Sub-Location starts with `P` go to the Purple
workbook; all other Sub-Locations go to BlueQGreenWD. The workflow preserves
each workbook's existing layout, updates its row-1 cat count to match that
workbook's roster, and fills Location, Cat Name, Code, Chip #, and Check-In.
The Location column contains the Sub-Location value. Chip # is the final four
Microchip digits, stored as text with a leading apostrophe. Check-In is the most
recent date in that cat's Check-In History. From Medical History, it fills the
weight columns for 9/26/26, 10/31/26, and 11/28/26; dates without a recorded
weight are written as `NA`. The workflow completes Check-In and weight lookups
for one cat before moving to the next. It does not create templates or populate
treatment fields.

Run `helpers.RulesHelper` from an IDE (or pass `--list`) to print the current
processing-rule catalog. Rules marked as awaiting criteria are documented but
do not calculate or apply a default yet.

Each populated workflow sheet is processed independently, one data row at a
time. New Animal, Check-In (including the optional Littermates? workflow),
Medical Procedure, Vaccinations, Diagnostics, Medical Check-Up, and
Prescriptions rows are processed in spreadsheet order. For a litter row,
column Q must be `Yes`, `No`,
or blank. When it is `Yes` and column R identifies the mother, the program
starts the litter entry from her record. If she is also listed in column B, she
is omitted from the litter information; otherwise, all cats in column B are
added as her kittens. Column R may be blank for a litter without a mother; in
that case, the program starts from the first cat in column B and adds all listed
cats to the litter. The litter record is submitted before the row's Check-In
record. Consecutive
prescriptions for the same animal reuse its current history page. The Check-In
By field defaults to `Data Collection` when its spreadsheet cell is blank; an
explicitly entered name is preserved. Before
processing a sheet, populated rows are compacted upward in their existing
order. After a row's submission is confirmed, that row is deleted and the
workbook is saved immediately, so a later failure does not leave
already-completed rows queued for resubmission. A row that fails is logged and
left in the workbook while processing continues with the next entry. Rows
whose animal-name cell contains the template placeholder
`All Fields` are skipped with a diagnostic message.
The Litter Information and Add a Litter controls are each awaited for up to 10
seconds, checking once per second. The Litter History panel is embedded in the
animal profile, so the workflow locates the Add a Litter link in its frame.
The Check-In Move Requested field accepts `Y` or `Yes`, case-insensitively.
On the New Intake - Add sheet, the first cat uses the `Add Animal` link and
subsequent cats use the `Add Another Animal` image link.
This selection is based on rows processed during the current run; after a
restart, the first remaining row is treated as the initial cat.
Before submission, the New Animal workflow checks Quick Search for an exact
name match. If the name is already in use, it tries the next numeric suffix
(for example, `Bobby`, `Bobby2`, `Bobby3`) and enters the first unused name.
This applies only when adding new cats.
Before updating an existing cat in another workflow, the program verifies that
Current/Last Location is `"O" Street Shelter`, `Foster a Feline Friend`,
`Foster Home`, `Long-Term Foster`, or `Short-Term Foster`. Missing or other
locations stop that row before any update is submitted; New Animal entries are
not subject to this check. A returned cat whose location is `With Adopter` is
handled through Check-In, not New Animal. That row must request a move, select
an approved destination, and assign a room before submission. The existing
Check-In diagnostic rule adds the Combo test; returned cats do not receive the
new-cat procedure or automatic vaccine entries.
When a New Intake - Add row reaches the Similar Animals page, the error output
includes the page title and URL and saves a screenshot under the system
temporary directory in `tch-workflow-failures`; the exact screenshot path is
printed to the console. If the `Add a Litter` control is missing after opening
Litter Information, the workflow reports the page details and saves a
screenshot in the same directory. Check-In selections are made from the site's
autocomplete suggestions; rejected submissions include the exact alert text
and save a screenshot for review.

Each launcher writes to its own workbook: the demo program uses
`src/main/resources/DCWorkbookDM.xlsx`, and production uses
`src/main/resources/DCWorkbook.xlsx`. Neither reads or updates the Desktop
workbook. Close the selected workbook in Excel before running, because
completed rows must be saved back to the file.

## Future investigation

- Validate current location and returned-cat placement for every cat in a
  multi-cat Check-In row and for a separately named litter mother. This is
  deferred; the current workflow checks only the first Check-In cat.
- Investigate using AI OCR to read medical intake forms directly from fax.
