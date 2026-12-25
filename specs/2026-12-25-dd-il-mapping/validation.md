# [AI-DRAFT] DD IL Mapping: Validation

## Automated

`.venv/bin/python -m unittest discover -s tests` passes. The mapping tests cover the rule types and check that every field uses a known rule.

## By hand

- [ ] F4 is the highlighted network.
- [ ] Every field matches the value beside its marker.
- [ ] A code missing from the lists shows `Not Covered`.
- [ ] F61, F83 and F85: decide the text.
- [ ] Process BV and Process EV both download, named after the insurer.
