# [AI-DRAFT] Denticon Mapping: Plan

How it is built today:

- Reading logic: Python, in `imagen_row_form.py` (`extract_fields_from_pdf_bytes`).
- Where every field comes from: `imagen_mappings/denticon.json`.
- The JSON does not replace the Python code. A `reader` line only describes a
  field; replacing it with another rule type overrides that field.

## Steps already done

1. Plan header: plan ID, group, carrier and employer.
2. Coverage table by category.
3. Benefit Plan Notes.
4. Mapping file and this spec.

## To change a field

1. Update the row in `requirements.md`.
2. Simple change: put a rule in the JSON. Otherwise change the Python reader and
   its `reads` text.
3. Add a test with made-up data.
4. Read every sample before and after; only the intended field may differ.

This reader is also the default, so a change here can affect every insurer that
is uploaded as Other (Denticon).
