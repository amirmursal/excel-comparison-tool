# [AI-DRAFT] Ameritas, Reliance Standard and Standard Insurance Mapping: Requirements

Status: **built, waiting for your review.** Based on the F-markers, notes and
highlights in one marked Ameritas sample (7 pages). Reliance Standard and
Standard Insurance are said to have the same format; no sample was available.

## Goal

An end user picks one of the three insurers, uploads its PDF, and gets filled
BV and EV output PDFs.

## Scope

**In:** one shared mapping (`ameritas.json`), two files that extend it, the
engine rules below, tests with made-up data. **Out:** changes to other carriers.

## Rules

| # | Rule | Where it comes from |
|---|---|---|
| R1 | Percentage is that of the row's Benefit Type (Type 1, 2 or 3) on page 1 | Markers beside Benefit Type |
| R2 | Limitations is the Frequency column | Markers |
| R3 | A "Not Covered" row gives `Not Covered` for both | F72-F75, F82-F85 |
| R4 | A service that is not printed stays empty | Same as DD WI |
| R5 | Age limits are the printed text (`To age 19`) | Your Principal review |

## Special fields

| F | Output | Source |
|---|---|---|
| F4, F98 | Not read: F4 is typed, F98 keeps the link value | Not marked |
| F11 | Family deductible minus the individual deductible used | Note |
| F12 | `Type 2, Type 3` becomes `Basic, Major` | My choice |
| F13, F22, F69 | `No info on web` | Notes |
| F17, F46, F47 | Root Canal **Retreatment** row | Marker position; see Q1 |
| F20 | The printed Missing Teeth text | My choice |
| F21 | `No`, or `Yes - Major 12 months` | Elimination Period |
| F45, F66 | `Yes` when a downgrade is mentioned, else `No` | Note, highlight |
| F52, F53 | `Pre Deter` | Note |
| F59 | The printed sentence about quadrants | Marker |
| F78, F79 | `No info on web - Pre Deter` | Note |
| F87-F90 | `Not Covered` when ortho is not covered, else empty | Notes; see Q2 |
| F91-F95 | `Next Eligible on MM/DD/YYYY` | Note |

## Open questions

- **Q1.** D3310 is listed in both Root Canals (No Frequency) and Root Canal
  Retreatment (1 in 12 months). The markers sit in the Retreatment row.
- **Q2.** The sample has no ortho coverage, so the layout of the ortho age
  limit, maximum, remaining and deductible is unknown.
- **Q3.** Reliance Standard and Standard Insurance need one real PDF each.
