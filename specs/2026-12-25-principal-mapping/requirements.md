# [AI-DRAFT] Principal Mapping: Requirements

Status: **built, waiting for your review.** Based on the F-markers, highlights
and notes in one marked Principal sample (11 pages).

## Goal

An end user picks **Principal** in the Imagen Row Form, uploads a Principal
"Eligibility and Benefits" PDF, and gets filled BV and EV output PDFs.

## User flow

1. Open the patient link and pick **Principal** as the PDF source.
2. Type **In** or **Out** in Provider Network Status. The upload waits for it.
3. Upload the PDF, named `<Patient Name> - <(PMS) Payer>.pdf`.
4. Check the form, complete anything empty, then Process BV or Process EV.

## Scope

**In:** `imagen_mappings/principal.json`, two general engine rules, tests with
made-up data. **Out:** any change to other carriers.

## Rules

| # | Rule | Where it comes from |
|---|---|---|
| R1 | In reads the "In Network PPO Benefits" table, Out the "Out Of Network Benefits" table | F6 and F7 are marked in both |
| R2 | A code's percentage is "Policy Pays" for the block's Unit (Preventive, Basic, Major) | Blocks print a Unit, no percent |
| R3 | No Frequency line, or `Frequency: None`, becomes `No Frequency` | Notes on F49 and F51 |
| R4 | A "Not Covered" block gives `Not Covered` for percentage and limitations | Markers F52, F60, F72-F75, F82-F85 |
| R5 | A code that is not printed stays empty | Same as DD WI |
| R6 | Age limits (F38, F41, F87) are the printed sentence, not a calculated age | Your review |

## Special fields

| F | Output |
|---|---|
| F4 | Typed by the user; not marked |
| F5 | `Calendar Year` becomes `01/01 - 12/31`; other text as printed |
| F12 | Classes whose individual deductible is not $0.00 |
| F13 | `Yes` when the annual maximum covers the Preventive column |
| F17 / F18 / F19 | Percent of D3310 / D4341 / D7140, as marked |
| F20 | `No MTC` when the clause "does not apply", else `MTC` |
| F21 | `No`, or `Yes - Major 12 months` |
| F22 | `Standard/Birthday Rule`; **not marked**, read from Additional Benefit Details |
| F29 | `Yes` when D0210 and D0330 share one block |
| F35 / F55 | First sentence only; the shared limit is answered in F56 |
| F42 | `Yes` when sealants are limited to permanent molars |
| F45 / F66 | `Yes` when an amalgam rate / alternate benefit applies |
| F59 | `No Limit` when there are no restrictions on quadrants per day |
| F69 | `Seat Date`, from the D2740 block |
| F91-F95 | Dates newest first, or `No History` |
| F98 | Member ID; replaces the link's Subscriber ID |

All other fields are read as printed beside their marker.

## Not proven by the sample

- **History with dates.** Every History cell says "No History".
- **Waiting periods by class.** The sample has none.
- **F22**, because it has no marker.
