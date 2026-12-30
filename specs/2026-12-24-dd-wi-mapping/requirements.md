# [AI-DRAFT] DD WI Mapping: Requirements

Status: **built, waiting for your review.** Based on the F-markers, notes and
highlights in one marked DD WI sample (132 pages).

## Goal

An end user picks **DD WI** in the Imagen Row Form, uploads a DD WI PDF, and
gets correctly filled BV and EV output PDFs without retyping what the PDF
already says.

## User flow

1. Open the patient link from the allocation Excel file.
2. Pick **DD WI** in the PDF source dropdown.
3. Upload the PDF, named `<Patient Name> - <(PMS) Payer>.pdf`. The payer is
   the one on the link.
4. Check the form, complete anything empty, then Process BV or Process EV.

## Scope

**In:** `imagen_mappings/dd_wi.json`, the general engine options listed below,
and tests using made-up data.

**Out:** output changes for any other carrier, changes to the patient link's
query parameters, and changes to excel-allocation.

## What the PDF looks like

| Part | Pages in the sample | Used for |
|---|---|---|
| Benefits summary | 1-6 | Plan, maximums, coverage, history |
| Procedure Code Search, one section per category | 7-132 | Percent and comments per code |

It is real text, so OCR is not needed. Reading it takes about 5 seconds.

**It differs from DD IL in ways that matter:**

1. **It covers the whole family.** Start date, amounts used and service
   history appear once per member. Taking the first match would give the
   subscriber's data for every patient.
2. **Codes have no "D".** `D0120` is printed as `00120`.
3. **There are three networks:** PPO, Premier and Out of Network. Every
   procedure row in the sample has the same percent in all three, so the
   sample cannot show a wrong-column mistake.
4. **It shows amounts used, not remaining.** Remaining must be calculated.
5. **Some codes appear twice,** as `Non-Ortho` and `Ortho`, with different
   answers. D9230 is not covered as Non-Ortho but 80% as Ortho.
6. **Long comments wrap** above and below the code's own line.

## General rules

| # | Rule |
|---|---|
| G1 | Values that differ by member come from the row for the patient named in the file name. The file name is "Last, First"; the PDF's Name and Coverage Dates column is "First M Last". Ignore case, middle initial and suffix. The date of birth settles namesakes and nicknames; if only it differs, fill the values and show a warning. If no member matches, leave them empty and show a message under the upload box. Never fall back to another member. |
| G2 | **Percentage** is the PPO percent on the code's row, where the markers are. `Not a Covered Benefit` or `None` becomes `Not Covered`. |
| G3 | **Limitations** is only the frequency part of the comment, such as `2 in a benefit year` or `24 month intervals`. Leave out deductible, age, pre-treatment and alternate benefit sentences. |
| G4 | Covered but no frequency becomes `No Frequency`. Not covered becomes `Not Covered`. |
| G5 | Use the `Non-Ortho` row when a code has both, except D7210 (see Q4). |
| G6 | If a code is missing from the PDF, leave it empty. The user may not have printed that category, so it does not prove "not covered". |
| G7 | Dates are `MM/DD/YYYY`, money is `$1500.00`, benefit period is `MM/DD - MM/DD`. |
| G8 | The PDF fills only empty form fields. Values from the link are kept. |

## Answers taken from the marked PDF

| # | Question | Answer | Where it comes from |
|---|---|---|---|
| Q1 | Do member values follow the patient? | Yes | Note on page 5: history is "also" based on patient |
| Q2 | Which network column? | PPO | Percent markers sit beside the PPO column |
| Q3 | Which row is F16 Major? | Dentures (5110) | Marker |
| Q4 | Which D7210 row? | Ortho | Marker on page 103 |
| Q7 | How is remaining calculated? | Maximum minus amount used | Text on page 1 |
| Q8 | Is D4910 combined with D1110? | Yes | Marker on "not in addition to regular adult prophylaxis" |
| Q9 | Ortho age limit | Printed age minus 1 | Note on page 1 |
| Q10 | F4 and F98 | Not read; F4 is typed, F98 keeps the link value | Not marked |
| Q11 | `D99` | Read as F99 | Position beside the carrier name |

Three outputs are **my choice**, because the PDF does not say what to print:

- F12 is `None` when no category has a deductible.
- F9 and F11 are `None` when the plan has no deductible.
- F7 and F89 are `$0.00` when more was used than the maximum.

## Field mapping

"Code" means the code's row in Procedure Code Search. "Summary" means pages 1-6.

### Plan and deductibles

| F | Form field | Source | Output |
|---|---|---|---|
| F1 | Group Name | Summary, `Group Name:` | As printed |
| F2 | Group Number | Summary, `Group Number:` | As printed |
| F3 | Effective Date of Plan | Patient's `Start` date | Date |
| F4 | Provider Network Status | Not marked | Entered by user |
| F5 | Calendar or Fiscal Year | `"Benefit Year" defined as` | `01/01 - 12/31` |
| F6 | Annual Max Amount | `Annual Maximums` | Money |
| F7 | Annual Max Remaining | F6 minus patient's Regular Annual Maximum Used | Money |
| F8 | Individual Deductible | `Annual Deductibles` | Money or `None` |
| F9 | Individual Deductible Remaining | F8 minus patient's Deductible Satisfied | Money |
| F10 | Family Deductible | `Annual Family Deductibles` | Money or `None` |
| F11 | Family Deductible Remaining | F10 minus the `FAMILY` row's Deductible Satisfied | Money |
| F12 | Deductible Applies to | Benefit Levels, `Deductible Applies` = Yes | Category names |
| F13 | Does Max Apply to Preventative | CheckUp Plus sentence | `No` if it says preventive is "not applied to the individual annual maximum"; `Yes` if that sentence is missing, the whole summary was read and the annual maximum is an amount; otherwise empty |

### Coverage and clauses

| F | Form field | Source | Output |
|---|---|---|---|
| F14 | Preventative | `Preventive(1110)` | Percent |
| F15 | Basic | `Basic Restor(2140)` | Percent |
| F16 | Major | `Rmvbl Prosth(5110)` | Percent |
| F17 | Endo | `Endodontics(3320)` | Percent |
| F18 | Perio | `Periodontics(4341)` | Percent |
| F19 | Oral Surgery | `Oral Surgery(7240)` | Percent |
| F20 | Missing Tooth Clause | "tooth was removed prior to coverage?" row | `No MTC` if "Yes, benefit is available", else `MTC` |
| F21 | Waiting Periods | Waiting Periods table | `No` if every duration is `None`, else `Yes` with the services |
| F22 | Coordination of Benefits | Line under that heading | As printed |

### Procedures

F-numbers are percentage / limitations unless stated.

| F | Code | Special rule |
|---|---|---|
| F23 / F24 | D0120 | |
| F25 / F26 | D0140 | |
| F27 / F28 | D0210, D0330 | One value if both match, otherwise list each |
| F29 | FMX/Pano shared | `Yes` if the summary says "Full Mouth **or** Panoramic" |
| F30 / F31 | D0220 | |
| F32 / F33 | D0274 | |
| F34 / F35 | D1110, D1120 | One value if both match, otherwise list each |
| F36 / F37 | D1206 | |
| F38 | Age Limit on Fluoride | From the D1206 comment, such as `0-18` |
| F39 / F40 | D1351 | "limited to one placement per tooth" becomes `1x Lifetime` |
| F41 | Age Limit on Sealants | From the D1351 comment |
| F42 | Perm Molars only | `Yes` if the comment limits it to permanent 1st and 2nd molars |
| F43 / F44 | D2391 | |
| F45 | Fillings Downgrade | `Yes` if the D2391 comment mentions an alternate or alternative benefit |
| F46 / F47 | D3310 | |
| F48 / F49 | D7140 | Non-Ortho row |
| F50 / F51 | D7210 | Ortho row, as marked |
| F52 / F53 | D7953 | |
| F54 / F55 | D4910 | |
| F56 | D4910 combined with D1110 | `Yes` if "not in addition to regular adult prophylaxis", else `No info on web` |
| F57 / F58 | D4341, D4342 | One value if both match, otherwise list each |
| F59 | Quads allowed in one day | Fixed: `No info on web` |
| F60 / F61 | D4381 | |
| F62 / F63 | D4355 | |
| F64 / F65 | D2740 | |
| F66 | Crowns Downgrade | `Yes` if the D2740 comment mentions an alternative benefit or allowance |
| F67 / F68 | D2950 | |
| F69 | Paid at Prep or Seat | "prep or seat date" row, such as `Seat Date` |
| F70 / F71 | D5110 | |
| F72 / F73 | D6010 | |
| F74 / F75 | D6057 | |
| F76 / F77 | D6058 | |
| F78 / F79 | D9110 | |
| F80 / F81 | D9223 | Non-Ortho row |
| F82 / F83 | D9230 | Non-Ortho row |
| F84 / F85 | D9944 | |

### Ortho, history and carrier

| F | Form field | Source | Output |
|---|---|---|---|
| F86 | Orthodontics | `Orthodontics(8010)` | Percent |
| F87 | Age Limits | `Dependent Orthodontic Age` | Printed age minus 1 |
| F88 | Ortho Lifetime Max | `Ortho Lifetime Maximums` | Money |
| F89 | Ortho LTM Remaining | F88 minus patient's Orthodontic Lifetime Used | Money |
| F90 | Ortho Deductible | `Orthodontics(8010)`, Deductible Applies | `No Ded` or `Yes` |
| F91 | Exam | Patient's Preventive History, `Exam` | Date, or `No History` if blank |
| F92 | Prophy | Same, `Cleaning` | Same |
| F93 | Bitewings | Same, `Bitewing X-rays` | Same |
| F94 | Fluoride | Same, `Fluoride` | Same |
| F95 | Pano / FMX | Same, `Full Mouth or Panoramic X-rays` | Same |
| F96 | Insurance Mailing Address | Page 1 header, PO Box and city lines | One line |
| F97 | Payer ID # | `Electronic Claims Payer ID:` | As printed |
| F98 | Subscriber ID | Not marked | Keep link value |
| F99 | Insurance Company/Phone # | Page 1 header and footer | `Delta Dental of Wisconsin / 800-236-3712` |

## Engine options added

All are general, so later carriers can use them. See
`imagen_mappings/README.md`.

| # | Option | Used by |
|---|---|---|
| E1 | `procedure`: percent, comment or frequency of a code | F23-F85 |
| E2 | `member_row`, `member_section`, `family_pdf`: the patient's own rows | F3, F7, F9, F89, F91-F95 |
| E3 | `remaining`: one field minus an amount used, never below zero | F7, F9, F11, F89 |
