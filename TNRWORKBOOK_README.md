# 🐈‍⬛ TNRWorkbook Process Guide 🐾

This guide covers the **Run TNR Workbook** (`TNRMaint`) workflow using `TNRWorkbook.xlsx` in your Desktop `TCH Workbooks` folder (or `src/main/resources/TNRWorkbook.xlsx` when run directly from an IDE).

> [!IMPORTANT]
> Always **save and close `TNRWorkbook.xlsx` in Excel** before running **Run TNR Workbook**.

---

## 📋 Workflow Order 🐱

`TNRMaint` signs into `https://ishelter.ishelters.com/` and processes sheets in this order:

1. **Add New Person** — Blank `Colony caretaker` defaults to checked (`No` keeps it unchecked).
2. **Add Colony** — Creates or reuses Release Areas.
   - `Verified New Colony` = `Yes` skips duplicate matching and creates directly.
   - Blank or `No` checks existing areas for matches, reuses likely matches (noting them in `Workflow Notes`), and leaves ambiguous matches for manual review.
3. **New Intake - Add** — Overwrites `Placeholder*` cats first, then creates new cats when no Placeholders remain.
4. **New Intake - Check-In** — **Halts all remaining steps if any Check-In row fails** (so `Release Info` cannot run out of order and get re-activated by a later Check-In).
5. **Release Info** — Marks TNR cats as `Returned to field` one day after their Check-In date.
6. **Medical Procedure** (includes `Spay - Pregnant` and `Neuter Cryptorchid`).
7. **Medical Check-Up**
8. **Vaccinations**
9. **Prescriptions**

*(Note: `TNRMaint` does not process `Updates` or `Diagnostics` sheets.)*

---

## 🏷️ TNR `New Intake - Add` Rules 😺

- **Defaults**: Blank `Animal Type`, `Status`, and `Ear-tipped` default to `Feral`, `Released Feral`, and checked (`Yes`).
- **Placeholder Overwrite (`Placeholder*`)**:
  - Before creating a new cat, Quick Search checks for any existing cat whose name starts with `Placeholder` (case-insensitive, regardless of location).
  - If found, that Placeholder profile is overwritten and reset (all fields, dropdowns, dates, and checkboxes are cleared/set to match the `New Intake - Add` row; `"Placeholder..."` is **not** kept in `Aliases`).
  - Once no `Placeholder*` cats remain, the workflow resumes creating new cat records normally.
  - Downstream Check-In, Medical, and Release steps run using the newly assigned cat name.
- **Microchip warning**: Microchips under 15 digits are still entered, and a `[Warning] Verify <Cat>'s microchip as the number entered was less than 15 digits` message is printed in the terminal at the end of the run.
- **Tag Number format warning**: Non-empty tag numbers are entered as-is, and if they do not match `(Vet) (Last 2 digits of Year) (# year vax)` (for example, `Vondra 26 - 1 year vax`), a warning is printed in the terminal at the end of the run.

---

## 💉 TNR Check-In, Release & Vaccine Defaults 🐈

- **Check-In defaults**: Blank `Type of Check-In` and `SAC Status` default to `TNR` and `Stray/at large`. `Fee`, `Colony Address`, `Colony City`, `Colony Region`, and `Colony Postal Code` follow `SAC Status`.
- **Caretaker/person lookup**: If a caretaker/person name is not found in iShelters' autocomplete suggestions, the terminal prints `[Check-In] '<Name>' was not found as an existing caretaker/person in iShelters (<Field>). Check the spelling or add them on 'Add New Person'.`
- **Halt on Check-In failure**: If `New Intake - Check-In` fails on any row, `TNRMaint` stops immediately before `Release Info` and all downstream medical/prescription steps.
- **Default TNR Vaccine**: `NewAnimalRuleHelper` auto-adds a `Needed` **`RCP - 1 year`** vaccination row (instead of the shelter age-based `RCP - adult initial` / `RCP - kitten A` rule) unless a matching `Given` row already exists.
- **Release Info**: Supports multi-cat rows (`;` separated), defaults `SAC Status` to `Returned to field`, and sets `Date Released` to `Check-In Date + 1 day`.
