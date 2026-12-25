# [AI-DRAFT] DD ToolKit Mapping: Plan

How it is built today:

- Reading logic: Python, in `imagen_row_form.py` (`extract_dd_toolkit_fields_from_pdf_bytes`).
- Where every field comes from: `imagen_mappings/dd_toolkit.json`.
- The JSON does not replace the Python code. A `reader` line only describes a
  field; replacing it with another rule type overrides that field.

## Steps already done

1. Text and OCR pages, with a second OCR pass for shaded code rows.
2. Page 1 tables, code rows, notes, then history.
3. Fixes from your review: file name, waiting period, sealants, fluoride, crowns
   downgrade, D4355 and history.
4. Mapping file and this spec.

## To change a field

1. Update the row in `requirements.md`.
2. Simple change: put a rule in the JSON. Otherwise change the Python reader and
   its `reads` text.
3. Add a test with made-up data.
4. Read every sample before and after; only the intended field may differ.
