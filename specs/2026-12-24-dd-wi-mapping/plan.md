# [AI-DRAFT] DD WI Mapping: Plan

Status: groups 1-4 and tasks 15-16 are done, except the open items in
`validation.md`. Task 18, the user's review, is next.

## How we got here

1. **DD INS and DD ToolKit** were built one field at a time, with a prompt for
   each ("pick X from table Y"). It worked, but took dozens of prompts and
   added Python for each carrier.
2. **DD IL** replaced that with a shared engine: F-markers on a sample PDF
   become a JSON file. The automatic draft got 56 of 93 fields right, left 12
   as `todo`, and 25 needed a format or business-rule fix.
3. **Guardian** reused the engine and added general options, including
   In/Out-of-Network values.
4. **DD WI** has a marked sample. A trial run of the draft tool found markers
   for 96 of 99 fields: all but F4, F98 and F99, which was typed `D99`.
   Many of its guessed rules are wrong because this layout is new, so the
   field mapping in `requirements.md` was worked out from the markers.

## Group 1: Settle the rules

1. Take the answers from the markers, notes and highlights in the PDF.
2. User adds a second DD WI PDF, ideally with **different percents per
   network** and a patient who is **not** the subscriber.
3. Update `requirements.md` with the answers.

## Group 2: Save a baseline

4. Run the DD IL and Guardian samples and save their output outside the repo,
   to prove later that they did not change.

## Group 3: Engine options (tests first)

5. E1: procedure block reader. Test one-line rows, wrapped comments, not
   covered, missing code, and a code with both Ortho and Non-Ortho.
6. E2: patient matching. Test subscriber, dependent, a name split over two
   lines, "Last, First" order, two similar names, and no match.
7. E3: subtraction. Test normal, `None`, and used more than the maximum.
8. Document each option in `imagen_mappings/README.md`.

Put the logic in `imagen_row_form.py`. `excel_comparison.py` should only pass
the patient's name through.

**Checkpoint:** all tests pass and the baseline is unchanged.

## Group 4: Write `dd_wi.json`

10. Summary fields: F1-F22, F29, F69, F86-F90.
11. Procedure fields: F23-F85, except F29 and F69.
12. History and carrier fields: F91-F97, F99.
13. Set `source: dd_wi`, `label: DD WI`, `payer: DD WI`, `ocr: false`,
    `ev_skip: ["plan_id"]`.
14. **Restart the app by hand.** Auto-restart only watches mapping files that
    existed when the app started, so it will not notice a new one.

**Checkpoint:** user compares every value with the sample.

## Group 5: Test and finish

15. Add `dd_wi` to `test_mapped_sources_are_registered`, plus a test that runs
    the real mapping on made-up text with at least two family members.
16. Run every check in `validation.md`.
17. If a rule was wrong, fix it in `requirements.md` first, then in the code.
18. User reviews the diff and decides when to commit and deploy.

## Known traps

| Symptom | Cause |
|---|---|
| New mapping or change does not appear | App not restarted, or the page kept its last read of that file. Restart, refresh, upload again. |
| Upload is refused | File name does not match the patient and payer on the link. |
| A field keeps its old value | The link already filled it (G8). |
| Upload stays locked although server tests pass | Page JavaScript bug. This happened with Guardian, so check in a browser. |
| Right values, wrong person | First member used instead of the patient (G1). |
