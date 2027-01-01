# [AI-DRAFT] DD IL Mapping: Requirements

Status: **the mapping was built earlier; this spec was written afterwards from it.** Based on the F-markers in one marked sample. Waiting for your review.

## Goal

An end user picks **DD IL**, uploads a Delta Dental of Illinois "Member
Eligibility and Benefits On Demand" print, and gets filled BV and EV output PDFs.

## User flow

1. Open the patient link and pick **DD IL** as the PDF source.
2. Upload the PDF, named `<Patient Name> - <(PMS) Payer>.pdf`.
3. Check the form, complete anything empty, then Process BV or Process EV.

## Scope

**In:** `imagen_mappings/dd_il.json`. DD VA, DD CO, DD KS and TruAssure share
it (`"extends": "dd_il"`); a field that differs goes in their own file. None of
the four has been checked with a real PDF yet.
**Out:** other Delta Dental insurers.

## Rules

| # | Rule | Where it comes from |
|---|---|---|
| R1 | A code's percentage is the one on the class row above its code list | Markers in the code search pages |
| R2 | A code that is not in the lists is `Not Covered` | Note: "If code not found means not covered" |
| R3 | Limitations come from the Commonly Requested Frequencies table | Markers |
| R4 | Category percentages (F14-F19) come from Covered Benefits | Markers |
| R5 | Information that is not on the web becomes `No info on web` | Notes |

## Special fields

| F | Output |
|---|---|
| F4 | The network tab printed in colour |
| F5 | Current Benefit Period as `MM/DD - MM/DD` |
| F12 | `Does not apply to: ...`, the services whose deductible answer is No |
| F13, F56, F63 | Always `No info on web` |
| F20 | `N` becomes `No MTC`, `Y` becomes `MTC` |
| F21 | Waiting period of the Crown Services row |
| F29 | `Yes` when a Full Mouth/Panoramic row exists |
| F31 / F81 | Always `No Frequency` |
| F38, F41, F87 | Printed age range |
| F42, F45, F59, F66 | Text of the Next Available column (F66 also Age Limit) |
| F47, F49, F51, F53 | `Not Covered`, or `No info on web` when covered |
| F68 | Same limitation as crowns |
| F75 / F77 | Same limitation as implants |
| F90 | `No Ded` or `Yes` |
| F91-F95 | `Next Available` and the date |

Every other field is read as printed; see `imagen_mappings/dd_il.json`.

## Not mapped

**F61, F83 and F85** (limitations of D4381, D9230 and D9944) have no rule and stay
empty. Tell me what they should say, for example `No info on web`.
