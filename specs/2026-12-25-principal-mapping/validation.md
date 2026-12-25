# [AI-DRAFT] Principal Mapping: Validation

## Automated

`.venv/bin/python -m unittest discover -s tests` passes. The `test_principal_*`
tests cover plan fields, service blocks, Out-of-network, waiting periods and
the In / Out prompt.

## By hand

- [ ] Principal appears in the PDF source dropdown.
- [ ] Uploading with Provider Network Status empty asks for In or Out.
- [ ] With In, every field matches the value beside its marker.
- [ ] With Out, deductibles and percentages match the second table.
- [ ] A PDF with service history shows the right dates in F91-F95.
- [ ] Process BV and Process EV download files named after Principal.
- [ ] Another carrier, such as Guardian, still fills as before.
