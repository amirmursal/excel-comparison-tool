# Imagen carrier mappings

Each `<source>.json` here adds a PDF source to the Imagen Row Form dropdown (no
Python changes), or describes a carrier that Python code reads (see "Carriers
read by Python"). Fields are keyed by the F-numbers of the "Imagen New BV Form" mapping doc (F1 Group Name … F99 Insurance Company/Phone #); the
F-number → form field table is `IMAGEN_F_FIELD_KEYS` in `imagen_row_form.py`.

## Adding a carrier

1. Mark a sample PDF with FreeText annotations next to each value: `F23`,
   `F65 & F68`, or with a rule in the note: `F31- No freq.`,
   `F48- If code not found means not covered.`
2. Draft the mapping:
   `python tools/draft_imagen_mapping.py "<marked sample.pdf>" dd_xx "DD XX"`
   → `imagen_mappings/dd_xx.draft.json` (drafts are not loaded).
3. Fix the `"type": "todo"` fields and anything wrong (each field keeps the
   text next to its marker in `_context`), then save as `dd_xx.json`.
4. Restart the app by hand (a new file is not noticed by the auto-restart). "DD XX" appears in the PDF source dropdown.

## Top-level keys

`source` (dropdown value), `label` (dropdown text), `payer` ((PMS) Payer),
`extends` (start from another source's keys and fields, for carriers with the same PDF layout; `fields` here override it), `ev_skip` (EV fields not required, e.g. `["plan_id"]`), `ocr` (OCR
image-only pages and pages whose text is drawn as outlines), `ocr_max_pages` (most pages OCR'd per PDF, 20 by default), `family_pdf` (`after` / `before` of the per-member table; the PDF lists the whole family: the
patient in the file name picks the member), `network_from_status` (Provider Network Status must say In or Out before the upload; each rule's `network.out` override is used for Out), `output_note` (optional line under the output PDF table).

## Rule types

| type | reads |
|---|---|
| `label` | `"Label: value"` line; `label`, optional `occurrence`, `after` |
| `regex` | `pattern` over the text; `group` or `template` (`"{1}, {2}"`) |
| `table_row` | row starting with `row` (regex); token of kind `pick` (`percent`, `money`, `yes_no`, `date`, `na` or a regex) at `index`; `occurrence`, `after`, `before` (stop at this line) |
| `table_rows_where` | (`name` regex reads the name, `with_value` adds the token) names of rows whose `pick` token at `index` equals `equals` (or differs from `not_equals`), between `after` and `before`; `none` when no row qualifies, `prefix` before the names |
| `column` | header table: `columns` (header names left→right), `row` (regex on the first column), `column` (a list joins several cells with `join`, default `"; "`) ; `align: "left"` for left-aligned (web) tables; `starts` = regex on a row's cells joined by tabs that begins a record (e.g. `[^\t]+\tIn-`) |
| `code_percent` | `code` / `codes`; `strategy` `class_header` (percent on the class row above the code list) or `same_line`; `not_found` |
| `highlighted` | which of `options` is printed in colour (selected tab) |
| `fixed` | `value` |
| `switch` | another field's value: `field` (`"F50"`), `cases`, `else`, `empty` |
| `waiting_from_dates` | row of effective dates (`after`, `row`): later than the first → `Yes - N months`, else `No` |
| `procedure` | "Procedure Code Search" pages (`00120 - Name`, then a row of percents and a comment): `code` / `codes`; `part` `percent` (`index` = network column), `comment` or `frequency`; `prefer` `Non-Ortho` (default) or `Ortho`. Empty when the code is not printed |
| `member_row` | the patient's row of a per-member table: `after`, `before`, `pick`, `index`; `row` reads a fixed row such as `FAMILY` |
| `member_section` | `pattern` inside the patient's part of a section: `after`, `before`; `empty` when listed but blank |
| `grid` | ruled table: `title`, `row`, `column` (regexes), `pattern` (group 1) picks part of the cell; merged cells count for every column they span. `columns` + `not_equals` lists the columns that differ (`none`, `prefix`, `with_value`) |
| `service_block` | ruled block per service with the codes in its first cell: `code` / `codes`; `part` `percent` (F14 / F15 / F16 for the block's Unit), `frequency`, `info` (`line` picks one of its lines), `history` or `shared`. Empty when the code is not printed |
| `service_row` | row of a Contributing Procedures / Service / Benefit Type / Frequency table: `service` (regex, written without spaces); `part` `percent` (F14 / F15 / F16 for its Benefit Type), `frequency`, `info` or `codes` |
| `next_eligible` | `Next Eligible on MM/DD/YYYY` from the lines named in `rows`, `after` |
| `code_row` | table with one row per code (code, name, Covered, Allowance, Coverage %, Limitation, Applied to Deductible / Maximum): `code` / `codes`; `part` `percent`, `limitation`, `deductible`, `maximum` or `shared`; `after` skips rows before that title. For `limitation`: `drop` / `pick` choose `~` pieces, `drop_part` leaves out whole `\|` parts |
| `code_rows_where` | `names` (`{"D2140": "Basic"}`) of the codes whose `part` matches `matches`; `none`, `prefix`, `with_value` |
| `code_history` | start dates of `codes` in a Start / End / Procedure table (`DOS D0120 12/07/2026, …`); `empty` when the table titled `printed` lists none |
| `under_label` | lines under `label` in its own column: `width` in points, up to `lines` lines; `page` (regex) must be on the page |
| `first_of` | the first of `rules` that finds a value |
| `field` | the value already read for `field` (`"F9"`), mostly inside `remaining`; `when` (regex) only if the text has it |
| `remaining` | field `of` (`"F6"`) minus the amount read by rule `less`, never below `$0.00` |

## Carriers read by Python

`dd_ins.json`, `dd_toolkit.json`, `metlife.json` and `denticon.json` have fields
like `{"type": "reader", "reads": "..."}`. Python code in `imagen_row_form.py`
reads those; `reads` only says where the value comes from. Editing `reads` or
deleting the field changes nothing.

To change one field, replace its line with any other rule, for example
`"F69": {"type": "fixed", "value": "Prep Date"}`. That rule wins when it finds a
value; when it finds nothing, the Python value stays. When the Python reader
changes, update `reads` too.

## Post steps (any rule)

`one_line` (line breaks become spaces), `dates` (`March 4, 2023` becomes `03/04/2023`),
`bullet` (regex picks one `•` note of the cell; `bullet_next` adds the following N), `frequency` (frequency phrase of the note, empty if none), `extract` (regex; `extract_template`), `contains_map` (`{regex: value}`, `else`), `add` (whole number, e.g. `-1`), `times_field` (count × another field's amount, e.g. `"F8"`), `money` (`$1500.00`), `map`
(`{"N": "No MTC"}`), `template` (`"Next Available {value}"`), `found` /
`missing` (Yes/No from whether anything was read), `default`.
