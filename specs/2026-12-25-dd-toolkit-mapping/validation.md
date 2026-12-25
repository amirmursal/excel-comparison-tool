# [AI-DRAFT] DD ToolKit Mapping: Validation

## Automated

`.venv/bin/python -m unittest discover -s tests` passes. The `test_dd_toolkit_*` tests cover the readers.

## By hand

- [ ] The downloaded file is named with "Delta Dental MI".
- [ ] F42 shows the full permanent molars text.
- [ ] F37 shows no age.
- [ ] F91-F95 show dates only.
- [ ] A plan with separate PPO and Premier percentages: check F14-F19 (Q1).
- [ ] Process BV and Process EV both download, named after the insurer.
