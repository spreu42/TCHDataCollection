# ⚖️ Weigh Day Process Guide 🐱

This guide covers **Run Weigh Day** (preparing `Weigh-Day.xlsx`) and **Enter weigh day results to iShelters** (exporting results to `DCWorkbook.xlsx`).

> [!IMPORTANT]
> Close `Weigh-Day.xlsx` (and `DCWorkbook.xlsx` when exporting) in Excel before running.

---

## 1. Preparing `Weigh-Day.xlsx` (**Run Weigh Day**) 🐾

`WeighDayWorkflow` signs into `https://ishelter.ishelters.com/` and reads all cats in the Active Animals By Location table at **`"O" Street Shelter`**:

- **Tabs & Sorting**:
  - Cats whose Sub-Location starts with `P` go to the **`Purple`** tab; all others go to **`Blue-Green-Q`**.
  - Both tabs are compacted upward (no blank rows from departed cats) and **sorted alphabetically by Location** (then Cat Name).
  - Cats that moved between `Blue-Green-Q` and `Purple` carry their historical weigh-day columns and Notes with them.
  - Location prefixes are bold and color-coded: `B` blue, `Q` red, `G` green, `P` purple.
- **Weigh-Day Columns & Visibility**:
  - Alternates **Advantage II** and **Frontline** each scheduled weigh day, creating `<date> Weight` and `<date> <Product>` columns right before `Recommended Dose`.
  - Keeps the **4 most recent** weigh-day groups visible on `Blue-Green-Q` and `Purple` and hides older ones.
- **Historical Backfill**:
  - For prior weigh-day groups, any blank or `NA` cell is checked against that cat's iShelters `Check-Ups` and `Medications` history for that date:
    - **Weight**: fills the recorded iShelters weight if present, or **`NA`**.
    - **Treatment**: fills the recorded **dose** if present in iShelters, **`x`** if a flea treatment was recorded without a dose, or **`NA`** if none was recorded.
  - Existing non-empty values (weights, doses, `x`, etc.) are preserved.
- **`Other last weight and date`**:
  - Shows each cat's latest iShelters `Check-Ups` weight if its date is not a scheduled weigh-day date (left blank otherwise).
- **Treatment Plan & `Recommended Dose`**:
  - Checks allergies (switches to the alternate product or marks `No - Allergy to ...`, and appends the alert text to `Notes`).
  - Checks **all** recorded flea treatments in iShelters `Medications` for an active window (`+3 months` for Bravecto, `+2 weeks` for other products) and marks `Skip - <Product> given on <date>` if any treatment is still active.
  - Calculates `Recommended Dose` for due cats using the newer of the last weigh-day weight or `Other last weight and date`:
    - **Advantage II**: `0.23` mL (`< 5 lb`), `0.4` mL (`5` to `< 9 lb`), `0.8` mL (`>= 9 lb`)
    - **Frontline**: `0.25` mL (`<= 5 lb`), `0.5` mL (`> 5 lb`)
- **`Weight Trending` Tab**:
  - Lists all active cats (`Blue-Green-Q` then `Purple`, sorted by Location) with live formulas referencing their roster row.
  - Places **`Other last weight and date`** directly between the last weigh day and the next/current weigh day (`NA` if none).
  - Shows **`NA`** for missing/`x` historical weights, keeps the 4 most recent weigh-day weight columns visible, and highlights `>= 5%` weight changes in yellow.

---

## 2. Exporting Results (**Enter weigh day results to iShelters**) 😻

Clicking **Enter weigh day results to iShelters** (`WeighDayWorkflow.exportResultsToDCWorkbook`) copies completed weights and given flea treatments from the latest weigh-day group in `Weigh-Day.xlsx` into `DCWorkbook.xlsx`:

- **Medical Check-Up**: Copies entered weights (`Given`, weigh-day date, weight in `lb`).
- **Prescriptions**: Copies given doses (`Advantage II` or `Frontline Plus`, **`Topical`** in `Route`, dose in `ml`, `One Time`, and weigh-day date as `Date Given`).
- Review `DCWorkbook.xlsx` if needed, then click **Run DC Workbook** to upload to iShelters.
