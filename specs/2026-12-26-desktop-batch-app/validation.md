# [AI-DRAFT] Desktop Batch App: Validation

## Automated (made-up data)

- [x] Links are read correctly: spaces, dates, empty values, IDs.
- [x] A different or empty (PMS) Payer changes nothing.
- [x] Matching: with and without payer, capitals, similar names, same name twice,
      two PDFs for one patient, PDF for nobody.
- [x] One broken PDF: the others still finish.
- [x] Export: folder name, file names, "(2)" on the second export.
- [x] No patient details are left after export or Close batch.
- [x] The screens refuse any program without the key.
- [x] All existing tests still pass.

## By hand, with the sample batches

- [x] MetLife: 6 matched, 1 missing PDF.
- [x] The same PDF gives the same values in the engine and on the web form
      (one or more samples of each carrier that has one).
- [x] Fix a field in Review, export, and see it in the PDF.
- [x] Denticon: the payer comes from the PDF.
- [ ] Cancel halfway, and close the app halfway: the batch can continue.

## On Windows

- [ ] Installs without admin rights on a user's computer.
- [ ] Works with the internet off.
- [ ] 40 PDFs finish while the computer stays usable; write down the time.
- [ ] Updates from one version to the next, and not during a batch.
- [ ] After export no working data is left.
