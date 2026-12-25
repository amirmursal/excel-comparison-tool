# [AI-DRAFT] DD INS Mapping: Validation

## Automated

`.venv/bin/python -m unittest discover -s tests` passes. The `test_dd_ins_*` tests cover the readers.

## By hand

- [ ] New layout: F42, F45, F59, F88, F89 and F95 are filled.
- [ ] Old layout: a PDF from before the website change still fills correctly.
- [ ] A plan without ortho: F86-F90 make sense.
- [ ] A dependent patient: values come from the right member.
- [ ] Process BV and Process EV both download, named after the insurer.
