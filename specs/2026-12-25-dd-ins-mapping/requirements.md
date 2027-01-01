# [AI-DRAFT] DD INS Mapping: Requirements

Status: **the reader was built and tuned earlier; this spec was written afterwards from the code.** Waiting for your review.

## Goal

An end user picks **DD INS**, uploads a Delta Dental Insurance Company portal
print, and gets filled BV and EV output PDFs.

## User flow

1. Open the patient link and pick **DD INS** as the PDF source.
2. Upload the PDF, named `<Patient Name> - <(PMS) Payer>.pdf`.
3. Check the form, complete anything empty, then Process BV or Process EV.

## Scope

**In:** old and new website layouts (the new one adds a Utilization column), screenshot pages.
**Out:** other Delta Dental insurers.

## Rules

| # | Rule | Where it comes from |
|---|---|---|
| R1 | Category percentages (F14-F19) come from the Benefits overview | Mapping doc |
| R2 | A procedure uses its own Benefits search block: heading percentage and Limitation column | Mapping doc |
| R3 | Screenshot pages are read with OCR; code headings are read again close up | OCR misread codes such as D2391 |
| R4 | A code that is not printed stays empty | Reader code; F52 and F82 are the exception |
| R5 | F39, F82, F84 and F86 show `-` when no percentage is printed, F52 `Not Covered`; F52, F39, F82 and F84 use Comments as limitation | Reader code |
| R6 | When a code has a block per member, the patient's member type picks it | Reader code |

## Special fields

| F | Output |
|---|---|
| F4 | First network in the Benefits overview |
| F9 / F11 | The **remaining** deductible, as the form label says |
| F13 | `Yes` when Preventive is a treatment type of the annual maximum |
| F21 | Waiting periods, in the wording the BV team asked for |
| F38 / F41 | Last covered age: "up to and not including age 19" gives `18`; see Q1 |
| F42 | Tooth code column, else the Tooth code pop-up |
| F45 / F66 | `No Downgrade` when the code has a percentage, else `Downgrade` |
| F56 | `Yes` when the D4910 limitation names D1110, else `No`; only the D4910 box is read |
| F59 | Sentence about quads, else `No Limit`; then the "Requires radiographs and periodontal charting" sentence, always added to `No Limit` |
| F60 / F61 | `Covered` or `Not Covered` |
| F69 | Always `Seat Date` |
| F88 / F89 | Maximums row whose treatment type is Orthodontics |
| F90 | `Ded Apply to Ortho - Deductible $100.00 & Remaining $0.00` or `No Ded for Ortho` |
| F91-F94 | Service dates of the last two years, else `No History` |
| F95 | All dates of D0210 and D0330, else `No History` |
| F98 | Member ID; replaces the link's Subscriber ID |

Every other field is listed in `imagen_mappings/dd_ins.json`.

## Open questions

- **Q1.** For Principal you asked for age limits as printed text. DD INS still
  gives a calculated age. Should it change too?
