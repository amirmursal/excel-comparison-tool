# [AI-DRAFT] Guardian Mapping: Validation

## Automated

`.venv/bin/python -m unittest discover -s tests` passes. The mapping tests cover the rule types and the network choice.

## By hand

- [ ] The upload is refused until Provider Network Status says In or Out.
- [ ] In: every field matches the value beside its marker.
- [ ] Out: percentages, maximums and deductibles use the Out values.
- [ ] F10 and F11 match the family deductible.
- [ ] F30, F61 and F90: decide (Q2, Q3).
- [ ] Process BV and Process EV both download, named after the insurer.
