# NH Dental carrier mappings

Carriers of the NH Dental form and the NH Dental desktop app only. Imagen has
its own in `imagen_mappings/`; neither side shows the carriers of the other.
The file format and all rule types are in `imagen_mappings/README.md`.

- `source` must start with `nh_` (other files are ignored).
- `"reader": "dd_ins"` starts from the Python reader that Imagen uses too. To
  change a field for NH only, replace its `"reader"` line here with any other
  rule: that rule wins when it finds a value.
- A change to the Python reader itself reaches both sides.
  `test_dd_ins_result_for_nh_is_pinned` fails when that changes the NH result of
  its sample.
- `"extends"` only finds other files in this folder.
