# [AI-DRAFT] Desktop Batch App: Requirements

Status: **approved 2026-12-26. Step 1 (batch engine) is built; step 2 (installer) works on Windows; step 3 (screens) is built and waits for a
test on Windows. Step 4 (updates) is not started.**

## Goal

A Windows app where a user picks one carrier, one allocation Excel and one
folder of PDFs, and gets a BV and an EV PDF for every patient.

About 10 users, about 40 PDFs per batch. All PDF reading happens on the user's
computer, so the server does no work.

## User flow

1. **Start:** pick the carrier, the Excel and the PDF folder. Enter Verified By
   and Date Verified (today is prefilled).
2. **Check:** a list shows each patient as Matched, Missing PDF or Needs a
   choice, plus the PDFs that belong to nobody. Nothing is read yet.
3. **Process:** PDFs are read about 4 at a time, with a progress count and Cancel.
4. **Review:** a table shows each patient as Ready, Needs fields or Failed.
   The button in a row opens the same form as today, already filled, with Save,
   Open PDF and previews. A PDF that cannot be read can be filled in by hand.
5. **Export:** BV and EV are saved for each patient who is ready.

## Rules

| # | Rule |
|---|---|
| R1 | One carrier per batch. The carrier picked decides how every PDF is read. |
| R2 | The (PMS) Payer column and the payer in the link are ignored. The user makes sure the Excel holds one carrier. |
| R3 | The payer printed on the form is the carrier picked. For Denticon it is the payer printed in the PDF. |
| R4 | Patient details come from the Link column. The link is read, never opened. |
| R5 | A PDF matches when its name starts with the Patient Name. `Name.pdf` and `Name - Payer.pdf` both work. Capitals and extra spaces do not matter. A PDF with more words than the patient name ("Doe, Jo Ann" for "Doe, Jo") can be another person, so the user chooses. |
| R6 | If a PDF fits two names, such as "Doe, Jo" and "Doe, Jo Ann", the longer name wins. |
| R7 | Two rows with the same name, or two PDFs for one patient, are never guessed: the user chooses. |
| R8 | A row without a usable link is listed with the reason. The others continue. A link that is in more than one sheet counts once. |
| R9 | One failed PDF does not stop the batch. It can be tried again. |
| R10 | Required fields are the same as today. BV and EV are checked separately, and a patient is Ready when both are complete. |
| R11 | Details a carrier needs are asked at the start. Guardian and Principal must have Provider Network Status (In or Out) before reading. For the others it is optional and fills the field only when the PDF does not print it. It applies to all rows and can be changed for one patient; for Guardian and Principal that reads the PDF again. |
| R12 | If the PDF prints a different patient name than the row, show a warning. Where the name cannot be read, say so instead of showing a match. |

## Export

```
<chosen folder>\2026-12-26 - MetLife\
    Doe, Jane-MetLife-70001-BV.pdf
    Doe, Jane-MetLife-70001-EV.pdf
```

- The folder is picked once and remembered.
- File names follow the same rule as today, including DD Toolkit, which uses the
  company name.
- Nothing is overwritten: a second export adds "(2)".
- The original Excel and PDFs are never changed.

## Privacy

- PDFs, the Excel and patient details never leave the computer.
- The app goes online only to check for and download updates.
- Working data is deleted after export or when the batch is closed. After a crash
  or after closing the app the user can continue or discard the batch.
- The app writes no log files.
- The screens are served only inside the computer, and only to the app window.

## Out of scope

Mixed carriers in one batch, Mac version, app signing, sending results to the
server, and changes to how any carrier is read. The web form stays as it is.
