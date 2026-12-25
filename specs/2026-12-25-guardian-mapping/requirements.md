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
| R2 | A percentage is the Coinsurance of the service row | Markers |
| R3 | Limitations is the frequency in the row's Message note about that code | Markers |
| R4 | No matching note gives `No Frequency` | Notes |
| R5 | History is the Last Visit column; "Date Not Found" gives `No History` | Markers |

## Special fields

| F | Output |
|---|---|
| F4 | Typed by the user before the upload |
| F10 / F11 | Members per family (or still open) times the individual amount |
| F12 | `Basic & Major only`, or `Preventive, Basic & Major` |
| F13 | Always `No Info on web` |
| F16 / F70 | Bridge row |
| F26 | D0140 note, in the Palliative row |
| F30 / F84 | Percentage of the **Fillings** row; see Q2 |
| F38, F41, F87 | `0 - ` and the age; see Q1 |
| F42, F45, F56, F66 | `Yes` when a note says so, else `No` |
| F52 / F53 | CDT code search for 7953; `Not Covered` when absent |
| F59 | Always `All 4 allowed` |
| F60 | `Covered` or `Not Covered` |
| F98 | Not read: filled by hand |
| F99 | Always Guardian and its phone number; please verify it |

Every other field is read as printed; see `imagen_mappings/guardian.json`.

## Not mapped

**F61** (D4381 limitation) and **F90** (ortho deductible) have no rule and stay
empty.

## Open questions

- **Q1.** For Principal you asked for age limits as printed text. Guardian still
  gives `0 - ` and the age. Should it change too?
- **Q2.** Is it right that PAs (F30) use the Fillings percentage while the other
  X-rays use the X-Rays row?
- **Q3.** What should F61 and F90 say?
