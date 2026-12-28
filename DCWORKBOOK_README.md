# 🐱 DCWorkbook Process Guide 🐾

This guide covers the **Run DC Workbook** (`StandardShelterMaint`) shelter workflow using `DCWorkbook.xlsx` in your Desktop `TCH Workbooks` folder (or `src/main/resources/DCWorkbook.xlsx` when run directly from an IDE).

> [!IMPORTANT]
> Always **save and close `DCWorkbook.xlsx` in Excel** before running **Run DC Workbook**, because completed rows are deleted and the workbook is saved after each row succeeds.

---

## 📋 Workflow Order 🐈

`StandardShelterMaint` signs into `https://ishelter.ishelters.com/` and processes sheets in this order:

1. **Add New Person** — Adds new caretakers/adopters/contacts before New Animal and Check-In so they are available in autocomplete. Proceeds through the existing-person prompt (`Continue`).
2. **New Intake - Add** — Creates new cat profiles (with automatic numeric suffixing via Quick Search if a name is already taken, e.g., `Bobby` → `Bobby2`).
   - **Microchip warning**: Any entered microchip number with fewer than 15 digits is still entered, and a `[Warning] Verify <Cat>'s microchip as the number entered was less than 15 digits` message is printed in the terminal at the end of the run.
   - **Similar Animals**: If iShelters shows the `Similar Animals` page, the row is left on the sheet and a screenshot is saved under the system temp directory in `tch-workflow-failures`.
3. **New Intake - Check-In** — Creates Check-In records (and optional Litter Information / Add a Litter records when `Littermates?` is `Yes`).
   - **Caretaker/person lookup**: If a person name (such as `Brought in By`, `Previous Owner`, or `Currently With`) is not found in iShelters' autocomplete suggestions, the terminal logs `[Check-In] '<Name>' was not found as an existing caretaker/person in iShelters (<Field>). Check the spelling or add them on 'Add New Person'.`
   - **Checked-In By**: Defaults to `Data Collection` when blank.
   - **General Comments**: Copies Return/Surrender Reason when blank.
4. **Existing Cat Updates** — Applies nonblank updates to existing cats (and renames, preserving the old name in `Aliases` separated by `; `).
5. **Existing Cat Moves** — Creates a new movement record (`Movement History` → `Add a Movement`) for one cat or a semicolon-separated list of cats (mass moves, e.g., `Kitten1; Kitten2; Kitten3`) whose Current/Last Location is not `With Adopter`, `None`, or blank.
   - Does **not** trigger automatic procedure, vaccine, or diagnostic rules.
   - `Date Moved` (cannot be in the future—same for `New Intake - Check-In`), `Moved By` (defaults to `Data Collection`), and `Location` are required; `Sub-Location` is required when `Location` is `"O" Street Shelter` and optional when `Location` is `Other  Vet`. `Currently With`, `General Comments`, and `Hidden Comments` are optional.
6. **Medical Procedure**
7. **Vaccination** (`Vaccinations`)
8. **Diagnostics**
9. **Medical Check-Up**
10. **Prescriptions** (consecutive prescriptions for the same cat reuse its current history page; `Route` is required by iShelters, e.g., `Topical` for flea treatments).

---

## 🏠 Returned Cat Processing 😺

A cat is identified as a **returned cat** during `New Intake - Check-In` when its **Current/Last Location** on iShelters is **`With Adopter`**:

- **Placement validation**: The `New Intake - Check-In` row must have:
  - `Move Requested` = `Yes` or `Y`
  - `Move Location` = an approved shelter/foster location (`"O" Street Shelter`, `Foster a Feline Friend`, `Foster Home`, `Long-Term Foster`, or `Short-Term Foster`)
  - `Sub-Location` (room) = non-blank
- **Profile `rtta` uncheck**: Before submitting the Check-In, the workflow checks the `rtta` checkbox on the cat's profile page and unchecks/submits it if it was checked.
- **Downstream medical entries**: Returned cats receive a fresh `Needed` **Combo (FIV & FeLV) test** on the Check-In date (since they do not have a `New Intake - Add` row), and do not receive automatic new-cat procedures or vaccines.

---

## 🩺 Automatic Medical & Diagnostic Rules (Shelter) 🐈‍⬛

- **Cats 4 months or older (or unknown DOB)**:
  - `Spaying/Neutering/Microchip Insertion` procedure `Needed` date defaults to the **Check-In date**.
  - `Combo (FIV & FeLV) test` diagnostic `Needed` date defaults to the **Check-In date**.
- **Kittens under 4 months**:
  - Checked in on or before their 9-week birthday: due on the **9-week birthday**.
  - Checked in after 9 weeks (and under 4 months): due **2 weeks after Check-In**.
- **First Vaccination (`Vaccinations`)**:
  - Under 6 months: `RCP - kitten A`, due at **6 weeks from DOB**.
  - 6 months or older (or unknown DOB): `RCP - adult initial`, due **2 weeks after Check-In**.
- **Overrides & Suppression**:
  - Manual `Needed` dates in the workbook override calculated dates.
  - Matching `Performed`/`Given` rows suppress generated `Needed` rows.
  - Entering `Microchip insertion` or `Spaying/Neutering` individually suppresses the combined `Spaying/Neutering/Microchip Insertion` row.

---

## ✅ Row Behavior & Safety 🧶

- Before processing a sheet, populated rows are compacted upward.
- After a row succeeds, it is deleted and the workbook is saved immediately.
- If a row fails, it is logged and left on the sheet while processing continues with the next entry.
- Rows with `All Fields` in the animal-name cell are skipped.
- Approved locations for updating existing cats are `"O" Street Shelter`, `Foster a Feline Friend`, `Foster Home`, `Long-Term Foster`, and `Short-Term Foster`.
