# [AI-DRAFT] Ameritas, Reliance Standard and Standard Insurance Mapping: Validation

## Automated

`.venv/bin/python -m unittest discover -s tests` passes. The `test_ameritas_*`
and `test_reliance_*` tests cover plan fields, service rows, ortho, and the
shared mapping.

## By hand

- [ ] All three appear in the PDF source dropdown.
- [ ] Ameritas: every field matches the value beside its marker.
- [ ] Reliance Standard: a real PDF fills correctly, including name and address.
- [ ] Standard Insurance: the same.
- [ ] A plan **with** ortho coverage: check F86-F90.
- [ ] Process BV and Process EV download files named after the insurer.
