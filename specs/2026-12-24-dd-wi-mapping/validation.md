# [AI-DRAFT] DD WI Mapping: Validation

DD WI is done when every required box is ticked. Record failures here rather
than ticking around them.

## 1. Automated tests

```
.venv/bin/python -m unittest tests.test_imagen_row_form
```

- [x] All tests pass. The baseline before this work is 194.
- [x] Each new engine option (E1-E3) has tests.
- [x] A DD WI test runs the real mapping on made-up family data.

## 2. Right patient (most important)

Upload the same family PDF once per member, using each member's name.

- [x] F3, F7, F9, F89 and F91-F95 match that member each time.
- [x] A dependent does not get the subscriber's history.
- [x] A name not in the PDF leaves these fields empty and shows a message.

## 3. Values match the sample

Compare by eye. Record pass or fail only, never patient values.

| Group | Fields | Result |
|---|---|---|
| Plan and deductibles | F1-F13 | |
| Coverage and clauses | F14-F22 | |
| Exams, X-rays, preventive | F23-F42 | |
| Fillings, endo, extractions, graft | F43-F53 | |
| Perio | F54-F63 | |
| Crowns, dentures, implants | F64-F77 | |
| Other services | F78-F85 | |
| Ortho | F86-F90 | |
| History | F91-F95 | |
| Carrier details | F96-F99 | |

Known answers from the sample that do not depend on the patient:

- [x] D0120: `80%`, `2 in a benefit year`
- [x] D0140: `80%`, `No Frequency`
- [x] D3310: `80%`, `24 month intervals`
- [x] D4355: `80%`, `1 per lifetime`
- [x] D5110 and D6010: `80%`, `5 year intervals` (wrapped comments)
- [x] D7953, D4381 and D9944: `Not Covered`
- [x] D9230: `Not Covered`, not the Ortho row's `80%`
- [x] F38 is `0-18` and F41 is `0-13`
- [x] F20 is `No MTC`, F45 is `Yes`, F69 is `Seat Date`
- [x] F87 is `24`, F88 is `$1500.00`, F90 is `No Ded`

## 4. Right network

- [x] In a test with different percents, the PPO value is used. The sample
      cannot prove this, because its three columns are the same.

## 5. Second PDF

- [ ] A different DD WI PDF also gives correct values.

**Not tested.** There is only one DD WI PDF, so this is proven on one plan.

## 6. In the browser

- [ ] **DD WI** is in the dropdown and sets (PMS) Payer to `DD WI`.
- [ ] A correctly named PDF fills the form. One named for another patient is
      refused.
- [ ] Values from the link are kept.
- [ ] Preview, Process BV and Process EV work, and both PDFs match the form.

## 7. Nothing else changed

- [x] DD IL and Guardian samples match the saved baseline.
- [ ] Guardian's In/Out lock still works in the browser.

## 8. Privacy and deploy

- [ ] No patient names, dates of birth, IDs or sample PDFs in the diff.
- [ ] After deploying, one DD WI PDF works on Railway.
