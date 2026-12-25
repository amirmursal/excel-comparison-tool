# [AI-DRAFT] Denticon Mapping: Validation

## Automated

`.venv/bin/python -m unittest discover -s tests` passes. The Denticon tests cover the readers.

## By hand

- [ ] The payer matches the Carrier column; a different link payer shows the message.
- [ ] A row that says "See plan notes" shows the note or an empty box.
- [ ] A plan with filled Benefit Plan Notes: F13, F42, F45, F56, F59 and F69.
- [ ] A plan without ortho: F87-F90 are `Not Covered`.
- [ ] EV asks for Plan ID.
- [ ] Process BV and Process EV both download, named after the insurer.
