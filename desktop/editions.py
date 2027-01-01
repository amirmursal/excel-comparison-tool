"""The two desktop apps built from this code. Each has its own name, carriers,
version, and folder on the computer, so both can be installed and open at once.

Kept free of other imports: the build (desktop.spec) reads it too.
"""

from typing import NamedTuple


class Edition(NamedTuple):
    key: str  # names the .exe, the installer and the saved-data folder
    name: str  # what the user sees
    script: str  # start file in desktop/
    version_file: str
    mappings: str  # folder with the carrier mappings
    page: str  # its form in imagen_row_form.FORM_PAGES
    min_carriers: int  # the self-test fails below this
    test_source: str  # carrier used by the self-test


IMAGEN = Edition(
    "ImagenBatch", "Imagen Batch", "app.py", "VERSION", "imagen_mappings", "imagen-row", 12, "ucci"
)
NH = Edition(
    "NHDental", "NH Dental", "nh_app.py", "VERSION-NH", "nh_mappings", "nh-dental", 1, "nh_dd_ins"
)
EDITIONS = (IMAGEN, NH)
