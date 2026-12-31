# [AI-DRAFT] DD ToolKit Mapping: Requirements

Status: **the reader was built and tuned earlier; this spec was written afterwards from the code.** Waiting for your review.

## Goal

An end user picks **DD ToolKit**, uploads a Delta Dental "Toolkit" print, and
gets filled BV and EV output PDFs. The insurance name on the output file is
"Delta Dental MI", not "Toolkit".

## User flow

1. Open the patient link and pick **DD ToolKit** as the PDF source.
2. Upload the PDF, named `<Patient Name> - <(PMS) Payer>.pdf`.
3. Check the form, complete anything empty, then Process BV or Process EV.

## Scope

**In:** text and screenshot versions of the print.
**Out:** other Delta Dental insurers.

## Rules

| # | Rule | Where it comes from |
|---|---|---|
| R1 | A percentage is the "%" of the code's row in Benefit Breakdown | Mapping doc |
| R2 | Limitations come from the notes printed under the code's table | Mapping doc |
| R3 | A table whose notes give no frequency becomes `No Frequency` | Mapping doc |
| R4 | Information the carrier does not give becomes `No info on web` | Your review |
| R5 | Used/max and met/deductible pairs: amount is after "/", remaining is the difference | Page 1 tables |

## Special fields

| F | Output |
|---|---|
| F8 - F12 | `No Ded` when the PDF says there is no deductible |
| F12 / F13 | The "applies to" text of the General category as printed |
| F14-F19 | Percent of D1110, D2140, D5110, D3310, D4341, D7210 |
| F20 | `No MTC` when teeth missing before coverage are paid, else `MTC` |
| F21 | Waiting Period Met Date of the Diagnostic table; `No` for N/A |
| F37 | Fluoride frequency without the age; the age goes in F38 |
| F41 | Every sealant age, for example `8 / 13` |
| F42 | Full permanent molars text with its ages |
| F44 | Frequency of the filling notes only, not the veneer note |
| F45 | All Minor Restorative notes as printed, the veneer note included |
| F53 | Empty: the carrier gives no D7953 frequency |
| F61 | `No info on web` when D4381 is covered without a note; empty when not covered |
| F63 | `No info on web` |
| F65 / F68 | The note with the crown frequency, wherever it prints |
| F66 | `Yes` only when D2740 is Optional or a crown note mentions a downgrade |
| F74 / F76 | From the Coverages search, not Benefit Breakdown |
| F83 | `Not Covered` when D9230 is not covered |
| F90 | `No Ded` when the plan has no deductible or the text does not mention ortho; `Ded Apply to Ortho` when it says so |
| F91-F95 | Service dates, from Office Visit or else Routine Procedures; `No History` when neither has one |
| F98 | Member Alternate ID; replaces the link's Subscriber ID |

Every other field is listed in `imagen_mappings/dd_toolkit.json`.

The output PDF also carries a note that this carrier does not give information
to TPA callers.

## Open questions

- **Q1.** When a plan has different percentages for PPO and Premier, the first
  pair is used. Should the patient's network decide?
- **Q2.** How should D2391 be shown when its row says "Optional"?
- **Q3.** Age limits F38 and F41 are numbers. For Principal you asked for the
  printed text. Should this change too?
