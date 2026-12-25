# [AI-DRAFT] MetLife Mapping: Validation

## Automated

`.venv/bin/python -m unittest discover -s tests` passes. The MetLife tests cover the readers.

## By hand

- [ ] An In-Network and an Out-of-Network PDF: F14-F19 use the right column.
- [ ] F20 is the opposite of the PDF's answer.
- [ ] A plan with no deductible: F8-F11 are `$0.00`.
- [ ] A plan with no ortho: F87-F89 are `Not Covered`.
- [ ] A plan that lists D9230: F82 is filled.
- [ ] Process BV and Process EV both download, named after the insurer.
