# [AI-DRAFT] UCCI Mapping: Validation

## Automated

`.venv/bin/python -m unittest discover -s tests` passes. The `test_ucci_*` tests
cover plan fields, code rows, waiting periods and history.

## By hand

- [ ] UCCI appears in the PDF source dropdown.
- [ ] Every field matches the value beside its marker.
- [ ] F91-F95 match all pages of the Service History.
- [ ] A PDF without the Service History print: missing history stays empty.
- [ ] A plan with a deductible and an annual maximum: check F6-F13.
- [ ] A plan with a waiting period or a downgrade: check F21, F45 and F66.
- [ ] Process BV and Process EV both download, named after the payer.
