"""The missing data Excel: a copy of the allocation Excel that says which
patients have empty fields (Remark "IBV") and where their PDFs are."""

import copy
import json
import os
from pathlib import Path
from urllib.parse import quote

import imagen_batch as engine
from imagen_batch import BatchError

REMARK = "Remark"
MISSING = "IBV"
COUNT = "Missing field count"
LOCATIONS = ("PDF Location", "PDF Location EV")  # BV has all fields, so it is first


def dropbox_folders():
    """[(synced folder, top folder)] of the Dropbox program on this computer.
    In a team's Dropbox the top folder is above the user's own folder."""
    files = [
        os.path.join(base, "Dropbox", "info.json")
        for base in (os.environ.get("APPDATA"), os.environ.get("LOCALAPPDATA")) if base
    ] + [os.path.expanduser("~/.dropbox/info.json")]
    found = []
    for name in files:
        try:
            with open(name, encoding="utf-8") as handle:
                accounts = json.load(handle)
            for account in accounts.values():
                if account.get("path"):
                    found.append((account["path"], account.get("root_path") or account["path"]))
        except (OSError, ValueError, AttributeError):
            continue
    return found


def _below(path, folder):
    """Parts of path below folder, or None when it is somewhere else."""
    try:
        return Path(os.path.realpath(path)).relative_to(os.path.realpath(folder)).parts
    except ValueError:
        return None


def pdf_link(path, folders=None):
    """Link to an exported PDF: on dropbox.com when it is in the Dropbox folder,
    else to the file on this computer.

    The dropbox.com link shares nothing: it opens only for people who are
    signed in and have the same folder. Dropbox does not document its form.
    """
    for synced, top in dropbox_folders() if folders is None else folders:
        for base in (top, synced):
            parts = _below(path, base)
            if parts:
                folder = "/".join(quote(part, safe="") for part in parts[:-1])
                return f"https://www.dropbox.com/home/{folder}?preview={quote(parts[-1], safe='')}"
    return Path(os.path.abspath(path)).as_uri()


def in_dropbox(path):
    return pdf_link(path).startswith("https:")


def _columns(sheet, header_row):
    """{title: column} of Remark, Missing field count and PDF Location, added at the end when the
    sheet does not have them."""
    titles = {}
    last = 0
    for cell in sheet[header_row]:
        text = str(cell.value or "").strip()
        if text:
            titles.setdefault(text.lower(), cell.column)
            last = cell.column
    columns = {}
    for title in (REMARK, COUNT) + LOCATIONS:
        column = titles.get(title.lower())
        if column is None:
            like = sheet.cell(header_row, last)
            last = column = last + 1
            cell = sheet.cell(header_row, column, title)
            if like.has_style:
                cell._style = copy.copy(like._style)
            letter = cell.column_letter
            sheet.column_dimensions[letter].width = 48 if title in LOCATIONS else 20
        columns[title] = column
    return columns


def write_missing_excel(rows, excel, folder):
    """Save the copy in folder and return its path. The original is not changed
    and an existing file is never replaced."""
    from openpyxl import load_workbook
    from openpyxl.styles import Font

    try:
        workbook = load_workbook(excel)
    except FileNotFoundError:
        raise BatchError("The allocation Excel was moved or deleted.")
    except PermissionError:
        raise BatchError("The Excel file cannot be opened. Close it in Excel and try again.")
    except Exception:
        raise BatchError("The Excel file cannot be read.")
    by_place, by_link, used = {row.where: row for row in rows}, {}, set()
    for sheet in workbook.worksheets:
        header = engine._link_header(sheet)
        if not header:
            continue
        header_row, link_column, _patient_column = header
        columns = _columns(sheet, header_row)
        for number in range(header_row + 1, sheet.max_row + 1):
            url = engine._cell_link(sheet.cell(number, link_column))
            row = by_place.get(f"{sheet.title}, row {number}")
            if row:
                used.add(row.row_id)
                if row.status != engine.BAD_LINK and engine.values_from_link(url) != row.link_values:
                    raise BatchError(
                        "The allocation Excel was changed after this batch was started, so the "
                        "remarks could land on the wrong patient. Put the original file back."
                    )
                by_link[url] = row
            else:
                row = by_link.get(url)  # the same patient again, in a second sheet
            if not row or not row.exported:
                continue
            if row.incomplete:
                sheet.cell(number, columns[REMARK], MISSING)
            sheet.cell(number, columns[COUNT], len(row.missing))
            for title, path in zip(LOCATIONS, row.exported):
                if os.path.isfile(path):
                    cell = sheet.cell(number, columns[title], os.path.basename(path))
                    cell.hyperlink = pdf_link(path)
                    cell.font = Font(color="0563C1", underline="single")
    if used != {row.row_id for row in rows}:
        raise BatchError(
            "The allocation Excel was changed after this batch was started. "
            "Put the original file back."
        )
    os.makedirs(folder, exist_ok=True)
    stem = os.path.splitext(os.path.basename(excel))[0]
    number, base = 1, os.path.join(folder, f"{stem} - missing data.xlsx")
    while os.path.exists(engine._numbered(base, number)):
        number += 1
    path = engine._numbered(base, number)
    try:
        workbook.save(path)
    except OSError:
        if os.path.exists(path):
            os.remove(path)
        raise
    return path
