# [AI-DRAFT] MetLife Mapping: Plan

How it is built today:

- Reading logic: Python, in `imagen_row_form.py` (`extract_metlife_fields_from_pdf_bytes`).
- Where every field comes from: `imagen_mappings/metlife.json`.
- The JSON does not replace the Python code. A `reader` line only describes a
  field; replacing it with another rule type overrides that field.

## Steps already done

1. Plan header, maximums and deductibles.
2. ADA code table, Plan Provisions and history.
3. Fallbacks for plans without a deductible or ortho.
4. Mapping file and this spec.

## To change a field

1. Update the row in `requirements.md`.
2. Simple change: put a rule in the JSON. Otherwise change the Python reader and
   its `reads` text.
3. Add a test with made-up data.
4. Read every sample before and after; only the intended field may differ.
