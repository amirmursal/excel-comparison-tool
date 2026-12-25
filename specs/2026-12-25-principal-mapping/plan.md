# [AI-DRAFT] Principal Mapping: Plan

1. **Read ruled tables.** `_MappedDocument.tables` reads each PDF's bordered
   tables once.
2. **Rule `grid`.** One cell of a network table by title, row and column,
   including merged cells.
3. **Rule `service_block`.** Percentage, frequency, notes or history of a
   procedure code from its block.
4. **Mapping.** `imagen_mappings/principal.json`, F1-F99 except F4, with
   `network_from_status` as Guardian uses.
5. **Tests** with made-up data, then the marked sample by hand.

Both rules are general, so later carriers can use them without Python changes.
