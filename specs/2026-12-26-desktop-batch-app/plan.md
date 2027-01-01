# [AI-DRAFT] Desktop Batch App: Plan

Each step ends with something you can try. The next starts after your OK.

## Step 1: Batch engine (built)

No screen yet. New file `imagen_batch.py`, which uses `imagen_row_form.py`:

- read the Excel and the links,
- match PDFs by patient name (R5-R7),
- read PDFs in parallel, each in its own process,
- check required fields and save BV and EV.

The matching is new code. Today's upload check on the web form also needs the
payer, and stays unchanged.

**Try it:** run the MetLife sample batch from the command line; the command is at
the top of `imagen_batch.py`.

## Step 2: Small Windows installer (done)

Done early because this is the riskiest part. One empty window plus one OCR
test, built by GitHub Actions on Windows. The installer includes Python and the
Tesseract OCR program, and installs per user, without admin rights.

The build also installs the result and checks it: OCR, output PDFs, four PDFs at
once, and the window. Files: `desktop/` and `.github/workflows/desktop-build.yml`.
The web app uses none of them.

**Try it:** install it on a Windows laptop, then on one of the users' computers.

## Step 3: Batch screens (built, test on Windows)

Start, Check, Process, Review and Export, in a desktop window. The screens are
web pages served only inside the computer, so the current form is reused.
Files: `desktop/session.py`, `desktop/server.py`, `desktop/pages/`.

**Try it:** a full MetLife batch on Windows.

## Step 4: Test without a build (built)

- `./desktop.sh` opens the app on the Mac from the source code.
- `./desktop.sh check` runs all tests, the app's self-test, and the sample PDFs
  against saved results.
- `./desktop.sh accept` saves the current sample results as the correct ones.

The saved results hold patient details. They stay beside the samples, outside
this public repository.

## Step 5: Windows check on every push (not started)

The existing build, install and self-test run by themselves, not only by hand.

## Step 6: Update app button (not started)

Decided 2027-01-01: updates come from the public GitHub repository, and
installing them is optional.

1. You push a version tag, such as `v1.1.0`. GitHub tests, builds, signs and
   publishes it as a beta. If a test fails, nothing is published.
2. Only the test computer is offered betas. After the check, the same file is
   released to everyone, without a new build.
3. At the start the app looks for a newer version and shows **Update app**.
   Without internet the app still works.
4. The button is off while PDFs are read. An unfinished batch is kept.
5. The app checks the signature, closes, installs and opens again.
6. GitHub tests an update from the old version, with an unfinished batch.

The first version with the button is installed by hand.

## Risks

| Risk | What we do |
|---|---|
| The app is not signed, so Windows may warn or a company policy may block it | Find out in step 2, on a real user's computer |
| Scanned PDFs are slow; one DD INS sample took over a minute on a Mac | Show progress; measure on Windows in step 3 |
| OCR may read slightly differently on Windows | Compare the samples on both before release |
| The GitHub repository is public | No sample PDFs, Excel files or passwords in the repository or the installer |
