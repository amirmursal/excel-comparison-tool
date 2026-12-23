"""Draft an Imagen carrier mapping from a sample PDF marked with F-numbers.

The sample PDF has FreeText annotations ("F23", "F65 & F68", "F31- No freq.")
placed next to the value each form field should take. This script reads
every marker, looks at the text on the same line, guesses a rule and writes

    imagen_mappings/<source>.draft.json

The loader skips *.draft.json files. Review the draft (every field has a
"_context" line and fields it could not work out are "type": "todo"), fix
it, then save it as imagen_mappings/<source>.json to turn the source on.

Usage (from the repo root, venv on):
    python tools/draft_imagen_mapping.py "<marked sample.pdf>" dd_xx "DD XX"
"""

import json
import os
import re
import sys

import pdfplumber

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))

import imagen_row_form  # noqa: E402

MONEY = re.compile(r"^\$\s*[\d,]+(?:\.\d+)?$")
PERCENT = re.compile(r"^\d{1,3}%$")
CODE = re.compile(r"^D\d{4}$")


def marker_entries(contents):
    """[(numbers, note)] from one annotation's text.

    "F65 & F68" -> [([65, 68], "")]; "F31- No freq." -> [([31], "No freq.")];
    a multi-line note gives one entry per line that names F-numbers.
    """
    entries = []
    for line in re.split(r"[\r\n]+", str(contents or "")):
        numbers = [int(n) for n in re.findall(r"\bF\s*(\d{1,3})\b", line, re.IGNORECASE)]
        note = re.sub(r"\bF\s*\d{1,3}\b", "", line, flags=re.IGNORECASE)
        note = re.sub(r"^[\s,&\-–:]+", "", note).strip()
        if numbers:
            entries.append((numbers, note))
        elif entries and note:
            entries[-1] = (entries[-1][0], (entries[-1][1] + " " + note).strip())
    return entries


def line_words(words, annot):
    """Words on the marker's line, left to right."""
    middle = (float(annot["top"]) + float(annot["bottom"])) / 2
    row = [w for w in words if float(w["top"]) - 4 <= middle <= float(w["bottom"]) + 4]
    return sorted(row, key=lambda w: float(w["x0"]))


def note_rule(note):
    """Rule from the marker's own note, or None."""
    lowered = note.lower()
    if "no freq" in lowered and "info" not in lowered:
        return {"type": "fixed", "value": "No Frequency"}
    if "no info" in lowered or "info on web" in lowered:
        return {"type": "fixed", "value": "No info on web"}
    return None


def header_phrases(row, gap=12):
    """Words of a heading row grouped into column names by horizontal gaps:
    [(name, centre x)]."""
    phrases = []
    for word in row:
        if phrases and float(word["x0"]) - phrases[-1][2] <= gap:
            name, x0, _x1 = phrases[-1]
            phrases[-1] = (name + " " + str(word["text"]), x0, float(word["x1"]))
        else:
            phrases.append((str(word["text"]), float(word["x0"]), float(word["x1"])))
    return [(name, (x0 + x1) / 2) for name, x0, x1 in phrases]


def column_rule(words, row, annot):
    """Column rule when a heading row (3+ text-only column names) sits above
    the marker's line on the same page. The marker sits just after its
    value, so the column is the heading nearest the marker; the row label is
    the line's text under the first heading.
    """
    if not row:
        return None
    top = float(row[0]["top"])
    above = {}
    for word in words:
        if top - 400 < float(word["top"]) < top - 2:
            above.setdefault(round(float(word["top"])), []).append(word)
    for y in sorted(above, reverse=True):
        heading = sorted(above[y], key=lambda w: float(w["x0"]))
        if any(re.search(r"\d", str(w["text"])) for w in heading):
            continue
        phrases = header_phrases(heading)
        if len(phrases) < 3:
            continue
        marker_x = float(annot["x0"])
        column = min(phrases, key=lambda p: abs(p[1] - marker_x))[0]
        first_centre = phrases[0][1]
        second_centre = phrases[1][1]
        label = [
            str(w["text"]) for w in row
            if abs((float(w["x0"]) + float(w["x1"])) / 2 - first_centre)
            < abs((float(w["x0"]) + float(w["x1"])) / 2 - second_centre)
        ]
        if not label:
            return None
        return {
            "type": "column",
            "columns": [name for name, _x in phrases],
            "row": re.escape(" ".join(label[:2])),
            "column": column,
        }
    return None


def guess_rule(row, annot, words=None):
    """Rule guessed from the words on the marker's line."""
    texts = [str(w["text"]) for w in row]
    line = " ".join(texts)
    codes = [t for t in texts if CODE.match(t)]
    if codes:
        strategy = "same_line" if re.search(r"\d%", line) else "class_header"
        return {"type": "code_percent", "code": codes[0], "strategy": strategy, "not_found": "Not Covered"}
    if ":" in line:
        label = line.split(":", 1)[0].strip()
        if 0 < len(label) <= 60:
            return {"type": "label", "label": label}
    right = float(annot["x1"])
    for kind, pattern, extra in (
        ("money", MONEY, {"money": True}),
        ("percent", PERCENT, {}),
    ):
        tokens = [w for w in row if pattern.match(str(w["text"]))]
        if tokens:
            # The token nearest to the right of the marker.
            after = [i for i, w in enumerate(tokens) if float(w["x0"]) >= right - 2]
            index = after[0] if after else 0
            name = " ".join(t for t in texts[:2] if not pattern.match(t))
            rule = {"type": "table_row", "row": re.escape(name), "pick": kind, "index": index}
            rule.update(extra)
            return rule
    return column_rule(words or [], row, annot) or {"type": "todo"}


def draft(pdf_path, source, label):
    fields = {}
    with pdfplumber.open(pdf_path) as pdf:
        for page_number, page in enumerate(pdf.pages, start=1):
            words = page.extract_words()
            for annot in page.annots or []:
                subtype = str((annot.get("data") or {}).get("Subtype", ""))
                if "FreeText" not in subtype:
                    continue
                row = line_words(words, annot)
                context = " ".join(str(w["text"]) for w in row)
                for numbers, note in marker_entries(annot.get("contents")):
                    rule = note_rule(note) or guess_rule(row, annot, words)
                    if note and "not covered" in note.lower() and rule.get("type") == "code_percent":
                        rule["not_found"] = "Not Covered"
                    for number in numbers:
                        key = "F%d" % number
                        entry = dict(rule)
                        entry["_context"] = "page %d: %s" % (page_number, context or "(no text on this line)")
                        if note:
                            entry["_note"] = note
                        entry["_field"] = imagen_row_form.IMAGEN_F_FIELD_KEYS.get(number, "?")
                        if key in fields:
                            fields[key].setdefault("_also", []).append(entry)
                        else:
                            fields[key] = entry
    ordered = dict(sorted(fields.items(), key=lambda kv: int(kv[0][1:])))
    unmarked = [
        "F%d" % n for n in sorted(imagen_row_form.IMAGEN_F_FIELD_KEYS) if "F%d" % n not in fields
    ]
    return {
        "source": source,
        "label": label,
        "payer": label,
        "ev_skip": ["plan_id"],
        "ocr": True,
        "_unmarked": unmarked,
        "fields": ordered,
    }


def main(argv):
    if len(argv) < 3:
        print(__doc__)
        return 2
    pdf_path, source = argv[1], argv[2].strip().lower()
    label = argv[3] if len(argv) > 3 else source.upper()
    result = draft(pdf_path, source, label)
    out = os.path.join(imagen_row_form.IMAGEN_MAPPINGS_DIR, source + ".draft.json")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    with open(out, "w", encoding="utf-8") as handle:
        json.dump(result, handle, indent=2, ensure_ascii=False)
        handle.write("\n")
    todo = [k for k, v in result["fields"].items() if v.get("type") == "todo"]
    print("Wrote", out)
    print("Marked fields:", len(result["fields"]), "| TODO:", ", ".join(todo) or "none")
    print("Not marked:", ", ".join(result["_unmarked"]) or "none")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
