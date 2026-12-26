# [AI-DRAFT] UCCI Mapping: Plan

1. **Rule `code_row`:** percentage, limitation, deductible and maximum from a
   table with one row per code. `code_rows_where` lists the matching classes.
2. **Rule `code_history`:** dates per code from the Service History pages. They
   are drawn, not text, so they are read with OCR and misread codes such as
   `DO120` are corrected.
3. **Rule `under_label`:** values printed below a heading in the page header.
4. **Rule `first_of`,** and `when` on `field`, for the remaining amounts.
5. **Mapping:** `imagen_mappings/ucci.json`.
6. **Tests** with made-up data, then the marked sample by hand.
