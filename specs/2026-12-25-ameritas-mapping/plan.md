# [AI-DRAFT] Ameritas, Reliance Standard and Standard Insurance Mapping: Plan

1. **`extends`:** a mapping file can start from another one, so the three
   insurers share one set of fields.
2. **Rule `service_row`:** reads the service tables by service name. Rows are
   split on the Benefit Type, because the borders are not always usable.
3. **Rules `next_eligible` and `field`,** and the `dates` and `one_line` steps.
4. **Mapping:** `ameritas.json`, then `reliance_standard.json` and
   `standard_insurance.json`, which only set the name and payer.
5. **Tests** with made-up data, then the marked sample by hand.

If one insurer turns out to differ, put only that field in its own file.
