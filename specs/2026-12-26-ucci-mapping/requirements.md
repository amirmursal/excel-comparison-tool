# [AI-DRAFT] UCCI Mapping: Requirements

Status: **built, waiting for your review.** Based on the F-markers, notes and
highlights in one marked United Concordia sample (48 pages).

## Goal

An end user picks **UCCI** in the Imagen Row Form, uploads a United Concordia
"My Patients' Benefits" PDF, and gets filled BV and EV output PDFs.

## User flow

1. Open the patient link and pick **UCCI** as the PDF source.
2. Upload the PDF, named `<Patient Name> - <(PMS) Payer>.pdf`.
3. Check the form, complete anything empty, then Process BV or Process EV.

The PDF should hold three prints: the patient page with a D8080 lookup, the
benefit details, and the Service History.

## Scope

**In:** `imagen_mappings/ucci.json`, five general engine rules, tests with
made-up data. **Out:** changes to other insurers.

## Rules

| # | Rule | Where it comes from |
|---|---|---|
| R1 | Each code uses its own row in "Benefit Details by Procedure" | Markers |
| R2 | Rows under "Wellness Benefits" are not used | Note: "this code may be multiple time" |
| R3 | Limitations is the Limitation column without "In Network" | Markers |
| R4 | No frequency listed becomes `No Frequency` | Note on page 16 |
| R5 | "No Coverage" becomes `Not Covered` for percentage and limitation | F52, F53 |
| R6 | A code that is not printed stays empty | Same as other insurers |
| R7 | Age limits are the printed text; "To Any Age" becomes `No Age Limit` | Note on page 9 |

## Special fields

| F | Output |
|---|---|
| F5 | `Calendar Year` becomes `01/01 - 12/31` |
| F6 | The Individual Maximum that is not lifetime, ortho or accident |
| F7 | Same as F6 when no maximum was applied yet, else the Remaining amount |
| F8 / F10 | Individual / Family by the printed name; see Q1 |
| F9 / F11 | Same as F8 / F10 when no deductible was applied yet, else empty |
| F12 | Prev, Basic, Major, Ortho whose "Applied to Deductible" is Yes, else `None` |
| F13 | "Applied to Maximum" of D0120, D1110 and D1120 |
| F14-F19 | Percent of D1110/D1120, D2140, D5110, D3310, D4341, D7210 |
| F20 | `No MTC` when the clause "will not apply", else `MTC` |
| F21 | `Yes - ...` when a limitation mentions a waiting period, else `No` |
| F22 | Text after "Cob Primary Determination" |
| F29 | `Yes` when D0210 and D0330 have the same limitation; see Q2 |
| F35 / F55 | Without "In Combination With ..."; that is answered in F56 |
| F42 | `Yes` when the sealant limitation says Permanent Molars |
| F45 / F66 | `Yes` when an alternate benefit applies, else `No` |
| F59 | `All 4 Quads` when nothing about quads is mentioned |
| F69 | `Seat Date` |
| F87 | "Canceled Enrollment Benefits" on the patient page, as marked |
| F88 | Lifetime ortho maximum; **not marked** |
| F90 | `No Ded` when the deductible does not apply to D8080 |
| F91-F95 | Every date per code, newest first, else `No History` |
| F97 | All payer IDs, as printed |
| F98 | Member ID; replaces the link's Subscriber ID |
| F99 | `United Concordia`; **not marked**, and no phone is printed; see Q3 |

## Open questions

- **Q1.** F8 sits beside Family Deductible and F10 beside Individual Deductible,
  the other way round from the form. Both say None. The mapping follows the
  printed names.
- **Q2.** The F29 note says "D0120 & D0330". It is read as D0210 and D0330.
- **Q3.** Which phone number should F99 show?

## Not proven by the sample

- A plan with a deductible or annual maximum that is partly used (F7, F9, F11).
- The wording of a waiting period (F21) or a downgrade on D2391 or D2740.
- An out-of-network dentist.
