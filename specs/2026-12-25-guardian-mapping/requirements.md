# [AI-DRAFT] Guardian Mapping: Requirements

Status: **the mapping was built earlier; this spec was written afterwards from it.** Based on the F-markers in one marked sample. Waiting for your review.

## Goal

An end user picks **Guardian**, uploads a Guardian benefits print, and gets
filled BV and EV output PDFs.

## User flow

1. Open the patient link and pick **Guardian** as the PDF source.
2. Type **In** or **Out** in Provider Network Status. The upload waits for it.
3. Upload the PDF, named `<Patient Name> - <(PMS) Payer>.pdf`.
4. Check the form, complete anything empty, then Process BV or Process EV.

## Scope

**In:** `imagen_mappings/guardian.json`, In and Out of network.
**Out:** other insurers.

## Rules

| # | Rule | Where it comes from |
|---|---|---|
| R1 | In reads the In-Network values, Out the Out-Network values | Provider Network Status, typed first |
| R1a | The In-Network row can carry the plan's own network name, e.g. "DG Preferred"; "Plan Allowance" is the same table as "Plan maximums" | Second layout, 12/31 |
| R2 | A percentage is the Coinsurance of the service row | Markers |
| R3 | Limitations is the frequency in the row's Message note about that code | Markers |
| R4 | No matching note gives `No Frequency` | Notes |
| R5 | History is the Last Visit column; "Date Not Found" gives `No History`, a date gives `Last DOS MM/DD/YYYY` | Markers, testing 12/28 |

## Special fields

| F | Output |
|---|---|
| F4 | Typed by the user before the upload |
| F8 - F11 | Only from the Deductibles table; In gives `No Ded` when it has no In row |
| F55 | Combined maximum, else the D4910 frequency, else the one shared with D1110 in the Cleanings row |
| F10 / F11 | The family amount, or members per family (F11: still open) times the individual deductible (F8) |
| F20 | `Yes` when the missing tooth exclusion applies, else `No` |
| F86 - F90 | All `Not Covered` when the Orthodontics row says so |
| F12 | `Basic & Major only`, or `Preventive, Basic & Major`; In uses the Out row when there is no In row |
| F13 | Always `No Info on web` |
| F16 / F70 | Bridge row |
| F26 | D0140 note, in the Palliative row |
| F30 / F84 | Percentage of the **Fillings** row; see Q2 |
| F38, F41, F87 | `0 - ` and the age; see Q1. F38 is `No Age Limit` when the note says so |
| F42 | `unrestored permanent molars` from the note, else `No` |
| F56 | `Yes` when a note combines or shares the D1110 and D4910 frequency (Periodontal Maintenance or Cleanings row), else `No` |
| F45, F66 | `Yes` when a note says so, else `No` |
| F52 / F53 | CDT code search for 7953; `Not Covered` when absent |
| F59 | `All 4 Quads - ` and the x-ray / charting note; `All 4 Quads` without the note |
| F60 | `Covered` or `Not Covered` |
| F65 / F71 | "at least 10 years old and is no longer useable" gives `1x10 years`; other wording as printed |
| F90 | `Ded does not apply to Ortho`; empty when the Deductibles table names Ortho |
| F98 | Not read: filled by hand |
| F99 | Always Guardian and its phone number; please verify it |

Every other field is read as printed; see `imagen_mappings/guardian.json`.

## Not mapped

**F61** (D4381 limitation) has no rule and stays empty.

## Open questions

- **Q1.** For Principal you asked for age limits as printed text. Guardian still
  gives `0 - ` and the age. Should it change too?
- **Q2.** Is it right that PAs (F30) use the Fillings percentage while the other
  X-rays use the X-Rays row?
- **Q3.** What should F61 say?
