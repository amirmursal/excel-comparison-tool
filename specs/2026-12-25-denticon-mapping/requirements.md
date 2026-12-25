# [AI-DRAFT] Denticon Mapping: Requirements

Status: **the reader was built and tuned earlier; this spec was written afterwards.** Checked against the 67 D-markers in one sample and the mapping document. Waiting for your review.

## Goal

An end user picks **Other (Denticon)**, uploads a Denticon insurance plan print,
and gets filled BV and EV output PDFs. It works for any insurer, because
Denticon prints them all in the same layout.

## User flow

1. Open the patient link and pick **Other (Denticon)** as the PDF source.
2. Upload the PDF, named `<Patient Name> - <(PMS) Payer>.pdf`.
3. Check the form, complete anything empty, then Process BV or Process EV.

## Scope

**In:** one layout for all insurers.
**Out:** patient history, which this PDF does not print.

## Rules

| # | Rule | Where it comes from |
|---|---|---|
| R1 | A percentage is %Coverage of the matching Coverage table category | Reader code |
| R2 | Limitations is the frequency column of the same row | Reader code |
| R3 | "See plan notes" is never copied. For exams, fluoride, sealants, D4910, D4381, D9230 and D9944 the note under Benefit Plan Notes is used | Reader code |
| R4 | Other "See plan notes" rows get a box on the page to type the note | Reader code |
| R5 | 0% shows as `Not Covered` | Reader code |
| R6 | When ortho is not covered, all ortho details become `Not Covered` | Reader code |

## Special fields

| F | Output |
|---|---|
| F1 | Last line of the Employer column, before "$" |
| F2 | Group No, joined when it wraps to a second line |
| F5 | Benefit year from the anniversary month |
| F12, F13, F21, F42, F45, F56, F59, F69 | Answers typed under Benefit Plan Notes |
| F3, F4, F7, F9, F11, F20, F22, F29, F66, F89, F97 | Normally typed by the user; read only when the PDF prints the form's own label |
| F38 / F41 | Maximum age; 0 with coverage gives `No Age Limit` |
| F87 | Maximum age; 0 gives `No Age Limit` |
| F52 / F53 | Row or plan note of D7953 |
| F91-F95 | Typed by the user |
| F98 | Not read: the link's Subscriber ID is kept |
| F99 | (PMS) Payer and the phone in the Carrier column |

The (PMS) Payer comes from the Carrier column; the page shows a message when it
differs from the link. Plan ID is required for EV here, unlike other sources.

Every other field is listed in `imagen_mappings/denticon.json`.

The mapping document numbers these fields D1-D67, not F1-F99. The two agree,
with one choice of source: D31 and D32 are marked above the Ded. Waived and
Waiting Period columns, but the answers are read from Benefit Plan Notes.

## Open questions

- **Q1.** The header prints "Missing tooth No" and "Non Dup Ben No". The document
  has no marker for them, so F20 and F22 stay empty. Should they be filled?
- **Q2.** F56: may "in combination with routine cleanings" in the D4910 note
  give `Yes`?
- **Q3.** F90 shows Ded. Waived as marked, so `NO` means the deductible is **not**
  waived. It is easy to read as "no deductible". Should the wording change?
- **Q4.** F88 is the Plan Ortho Maximum as marked. In the sample, the notes print
  a different ortho maximum. Which one is right?

## Not proven by the sample

Only one sample was available. It has no Benefit Plan Notes answers for F13, F42,
F45, F56, F59 and F69, and no frequency for F63, F65, F68, F79 and F81.
