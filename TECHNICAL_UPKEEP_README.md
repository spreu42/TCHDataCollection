# 🛠️ Technical Upkeep & Developer Guide 🐈

This guide covers building, packaging, architecture, demo launchers, and maintenance notes for the TCH Data Collection project.

---

## 🧩 Architecture & Packages 🐾

- `src/main/java/launchers/` — Desktop GUI (`TCHLauncher`) and CLI/IDE entrypoints (`StandardShelterMaint`, `TNRMaint`, `StandardShelterMaintDM`, `TNRMaintDM`, `DesktopWorkspace`).
- `src/main/java/prod/` — Production iShelters workflows (`NewAnimalWorkflow`, `CheckInWorkflow`, `UpdatesWorkflow` in `helpers`, `MedicalProcedureWorkflow`, `VaccinationWorkflow`, `DiagnosticsWorkflow`, `MedicalCheckUpWorkflow`, `PrescriptionWorkflow`, `ReleaseWorkflow`, `ColonyWorkflow`, `LitterWorkflow`).
- `src/main/java/demo/` — Demo iShelters workflows (`*DM` classes) targeting `https://ishelter.demoshelters.com/login.php`.
- `src/main/java/helpers/` — Shared utilities (`WorkflowSupport`, `RulesHelper`, `NewAnimalRuleHelper`, `DiagnosticRuleHelper`, `CatIncrementer`, `AutocompleteHelper`, `DateHelper`, `FormHelper`, `SpreadsheetRowHelper`, `VaccineCodeHelper`, `MedicationCodeHelper`, `AddPersonWorkflow`, `UpdatesWorkflow`).
- `src/main/java/weighday/` — Weigh Day automation (`WeighDayWorkflow`).
- `src/main/resources/` — Workbook templates (`templates/DCWorkbook.xlsx`, `templates/TNRWorkbook.xlsx`, `Weigh-Day.xlsx`) and dev workbooks (`DCWorkbook.xlsx`, `DCWorkbookDM.xlsx`, `TNRWorkbook.xlsx`, `TNRWorkbookDM.xlsx`).

---

## 📦 Build & Package the Windows Installer 🐱

1. Build the shaded JAR (`target/tch-launcher.jar`):
   ```cmd
   mvn clean package
   ```
   *(If `TCH Data Collection.exe` is open or locked under `target\dist`, close it or run `mvn package`.)*
2. Build the standalone Windows app-image and installer zip (`target\dist\TCH-Data-Collection-Installer` and `target\dist\TCH-Data-Collection-Installer.zip`, bundling Java 25):
   ```powershell
   powershell -NoProfile -ExecutionPolicy Bypass -File installer\build-windows-package.ps1
   ```
3. To install/update on a PC, close **TCH Data Collection** and run `target\dist\TCH-Data-Collection-Installer\Install-TCH.bat`.

---

## 💻 Running from an IDE 🧶

- Set the working directory to the project root.
- **Production launchers**:
  - `launchers.StandardShelterMaint.main` (reads `src/main/resources/DCWorkbook.xlsx`, uses `USER_PROD` / `PASS_PROD`)
  - `launchers.TNRMaint.main` (reads `src/main/resources/TNRWorkbook.xlsx`, uses `USER_PROD` / `PASS_PROD`)
  - `weighday.WeighDayWorkflow.main` (updates `Weigh-Day.xlsx` in Desktop `TCH Workbooks`, uses `USER_PROD` / `PASS_PROD`)
- **Demo launchers**:
  - `launchers.StandardShelterMaintDM.main` (reads `src/main/resources/DCWorkbookDM.xlsx`, uses `TCH_USER` / `TCH_PASSWORD`)
  - `launchers.TNRMaintDM.main` (reads `src/main/resources/TNRWorkbookDM.xlsx`, uses `TCH_USER` / `TCH_PASSWORD`)
- **Rule catalog**:
  - Run `helpers.RulesHelper.main` (or pass `--list`) to print the current processing-rule catalog.

---

## 📝 Logs & Failure Artifacts 😺

- **Desktop launcher logs**: `%LOCALAPPDATA%\TCHDataCollection\logs\tch-launcher.log`
- **Failure screenshots**: Saved under the system temporary directory in `tch-workflow-failures` (exact paths are printed to the console).

---

## 🔍 Future Investigation 🐈‍⬛

- Validate current location and returned-cat placement for every cat in a multi-cat Check-In row and for a separately named litter mother (currently only the first Check-In cat is validated).
- Investigate using AI OCR to read medical intake forms directly from fax.
