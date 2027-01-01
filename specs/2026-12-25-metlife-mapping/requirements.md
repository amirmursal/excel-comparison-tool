# [AI-DRAFT] MetLife Mapping: Requirements

Status: **the reader was built and tuned earlier; this spec was written afterwards from the code.** Waiting for your review.

## Goal

An end user picks **MetLife**, uploads a MetLife provider portal print, and gets
filled BV and EV output PDFs.

## User flow

1. Open the patient link and pick **MetLife** as the PDF source.
2. Upload the PDF, named `<Patient Name> - <(PMS) Payer>.pdf`.
3. Check the form, complete anything empty, then Process BV or Process EV.

## Scope

**In:** In-Network and Out-of-Network plans.
**Out:** other insurers.

## Rules

| # | Rule | Where it comes from |
|---|---|---|
| R1 | A code's percentage is Benefit Level, its limitation is Frequency Limit, in "Search procedures by ADA codes" | Reader code |
| R2 | Category percentages (F14-F19) use the In or Out column that matches F4 | Reader code |
| R3 | A category that is not printed uses a code: D1110, D2140, D5110, D3310, D4341, D7140 | Reader code |
| R4 | Plan answers come from Plan Provisions | Reader code |
| R5 | A code that is not printed stays empty | Reader code |
| R6 | "No deductible for this plan type" gives `$0.00`; "Orthodontics is not covered" gives `Not Covered` in F86-F90 | Plan wording |

## Special fields

| F | Output |
|---|---|
| F4 | Read from the PDF, not typed |
| F13 | `Yes` when the annual maximum text contains Preventive |
| F20 | The **opposite** of the printed answer: the PDF asks whether teeth lost earlier are covered |
| F21 | Basic and Preventive waiting period; the Major one is not used, see Q1 |
| F22 | `Regular COB` becomes `Standard` |
| F29 | `Yes` when D0210 and D0330 have the same limit |
| F40 / F42 | D1351 limit, split: the frequency, then the tooth text |
| F59 | Part of the limit after the first comma or slash, else `No Restriction` |
| F91-F95 | Last Date of Service per code, else `No History` |
| F97 | Always `65978`; please confirm with MetLife |
| F98 | Not read: the link's Subscriber ID is kept |

Every other field is listed in `imagen_mappings/metlife.json`.

## Open questions

- **Q1.** Should F21 also mention a waiting period that applies to Major only?

## Not proven by the samples

- **F82** (D9230 percentage) is empty in all nine samples.
