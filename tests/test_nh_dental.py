"""NH Dental: the Imagen form and desktop app with its own carriers.

All names, dates and IDs are made up.
"""

import json
import os
import re
import sys
import unittest
from unittest import mock

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
for folder in (ROOT, os.path.join(ROOT, "tests")):
    if folder not in sys.path:
        sys.path.insert(0, folder)

import imagen_batch as batch  # noqa: E402
import imagen_row_form as form  # noqa: E402
from desktop import editions  # noqa: E402
from desktop.app import version  # noqa: E402
from desktop.server import create_app  # noqa: E402
from desktop.session import Session, app_folder  # noqa: E402
from test_imagen_batch import HEADERS, BatchTestCase, link, pdf_bytes, write_excel  # noqa: E402

NH_DD_INS = "nh_dd_ins"
QUERY = (
    "?patient_name=Doe%2C+Jane&patient_dob=01%2F15%2F2010&pms_payer=DD+of+CA"
    "&location=North+Office&pms_patient_id=678"
)

# A made-up DD INS print, and what NH reads from it.
DD_INS_LINES = [
    "Member ID: 123456789", "Group number: 01234-00001", "Group name: Acme Tools",
    "Benefits overview", "Treatment type Contract benefit level",
    "Preventive", "100% 100% 100%", "Routine Cleanings and Fluoride Treatment",
    "Restorative", "80% 80% 80%", "Endodontics", "80% 80% 80%",
    "Periodontics", "50% 50% 50%", "Oral & Maxillofacial Surgery", "50% 50% 50%",
    "Prosthodontics; Fixed", "50% 50% 50%",
    "Maximums", "Calendar Individual Maximum Preventive $2,000.00 $500.00 $1,500.00",
    "Deductibles", "Calendar Individual Deductible Restorative $50.00 $0.00 $50.00",
    "Calendar Family Deductible Restorative $150.00 $0.00 $150.00",
    "D0120 - Periodic oral evaluation 100%", "D0140 - Limited oral evaluation 100%",
    "D2740 - Crown 50%", "D9230 - Nitrous oxide 0%",
]
NH_RESULT = {
    "annual_max_amount": "$2,000.00",
    "annual_max_remaining": "$1,500.00",
    "individual_deductible": "$50.00",
    "individual_deductible_met": "$50.00",
    "family_deductible": "$150.00",
    "family_deductible_met": "$150.00",
    "group_number": "01234-00001",
    "provider_network_status": "Preventive",
    "preventative": "100%",
    "basic": "80%",
    "major": "50%",
    "endo": "80%",
    "perio": "50%",
    "oral_surgery": "50%",
    "periodic_exams": "100%",
    "limited_exams": "100%",
    "crown_d2740": "50%",
    "crowns_downgrade": "No Downgrade",
    "paid_at_prep_or_seat": "Seat Date",
    "nitrous_d9230": "0%",
    "ortho_deductible": "No Ded for Ortho",
    "bone_graft_d7953": "-",
    "bone_graft_d7953_source": "columns",
}


def read(path):
    with open(os.path.join(ROOT, path), encoding="utf-8") as handle:
        return handle.read()


def complete():
    values = {key: "x" for key in form.ALL_FORM_FIELD_KEYS}
    values.update(
        patient_name="Doe, Jane", appointment_date="01/02/2026", pms_payer="DD INS",
        effective_date_of_plan="01/02/2026", date_verified="01/02/2026", pms_patient_id="678",
    )
    return values


def printed(data):
    """PDF bytes without the creation time and the ID made from it."""
    data = re.sub(rb"/(CreationDate|ModDate) \(.*?\)", b"", data)
    return re.sub(rb"/ID\s*\[.*?\]", b"", data, flags=re.DOTALL)


class MappingTest(unittest.TestCase):
    def test_carriers_are_apart_from_imagen(self):
        nh, imagen = dict(form.NH_PAGE.choices), dict(form.IMAGEN_PAGE.choices)
        self.assertEqual(nh, {NH_DD_INS: "DD INS"})
        self.assertFalse(set(nh) & set(imagen))
        self.assertFalse([key for key in imagen if key.startswith(form.NH_SOURCE_PREFIX)])

    def test_every_nh_file_is_loaded_and_names_a_known_reader(self):
        readers = {source for source, _label in form.PDF_SOURCE_CHOICES}
        names = [n for n in os.listdir(form.NH_MAPPINGS_DIR) if n.endswith(".json")
                 and not n.endswith(".draft.json")]
        sources = [json.loads(read(f"nh_mappings/{name}"))["source"] for name in names]
        self.assertEqual(sorted(sources), sorted(form.NH_CARRIER_MAPPINGS))
        for mapping in form.NH_CARRIER_MAPPINGS.values():
            if "reader" in mapping:
                self.assertIn(mapping["reader"], readers)

    def test_dd_ins_starts_from_the_shared_reader(self):
        self.assertIs(
            form.pdf_reader_for_source(NH_DD_INS), form.extract_dd_ins_fields_from_pdf_bytes
        )
        self.assertEqual(
            form.ev_required_field_keys(NH_DD_INS), form.ev_required_field_keys("dd_ins")
        )

    def test_a_rule_reaches_only_its_own_side(self):
        rule = {"F4": {"type": "fixed", "value": "Changed"}}
        reader = mock.Mock(side_effect=lambda _b: ("text", {"provider_network_status": "PPO"}))
        for changed, other, mappings in (
            (NH_DD_INS, "dd_ins", form.NH_CARRIER_MAPPINGS),
            ("dd_ins", NH_DD_INS, form.CARRIER_MAPPINGS),
        ):
            mapping = {**mappings[changed], "fields": rule}
            with mock.patch.dict(mappings, {changed: mapping}), \
                    mock.patch.object(form, "extract_dd_ins_fields_from_pdf_bytes", reader), \
                    mock.patch.object(form, "_MappedDocument"):
                self.assertEqual(
                    form.pdf_reader_for_source(changed)(b"")[1]["provider_network_status"],
                    "Changed",
                )
                self.assertEqual(
                    form.pdf_reader_for_source(other)(b"")[1]["provider_network_status"], "PPO"
                )

    def test_dd_ins_result_for_nh_is_pinned(self):
        """Fails when a change for Imagen also changes what NH reads. If NH
        should change too, update NH_RESULT. If not, keep the old value for NH
        with a rule in nh_mappings/dd_ins.json."""
        found = form.pdf_reader_for_source(NH_DD_INS)(pdf_bytes(DD_INS_LINES))[1]
        self.assertEqual({k: v for k, v in found.items() if not k.startswith("_")}, NH_RESULT)

    def test_same_pdf_and_file_name_as_imagen(self):
        values = complete()
        for variant in ("bv", "ev"):
            nh, imagen = (
                form.build_output_pdf_bytes(dict(values), variant=variant, source=source)
                for source in (NH_DD_INS, "dd_ins")
            )
            self.assertEqual(printed(nh), printed(imagen))
            self.assertEqual(
                form.output_pdf_download_name(values, variant, NH_DD_INS),
                f"Doe, Jane-DD INS-678-{variant.upper()}.pdf",
            )


class WebFormTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        import excel_comparison

        cls.client = excel_comparison.app.test_client()

    def test_link_opens_the_nh_form(self):
        html = self.client.get("/nh-dental" + QUERY).get_data(as_text=True)
        self.assertIn("<title>NH Dental Form</title>", html)
        for value in ("Doe, Jane", "DD of CA", "North Office"):
            self.assertIn(f'value="{value}"', html)
        self.assertIn('<option value="nh_dd_ins">DD INS</option>', html)
        self.assertNotIn('<option value="dd_ins">', html)
        self.assertNotIn('<option value="metlife">', html)
        self.assertNotIn("/imagen-row", html)

    def test_imagen_form_has_no_nh_carrier(self):
        for url in ("/imagen-row", "/" + QUERY):
            html = self.client.get(url).get_data(as_text=True)
            self.assertIn("<title>Imagen Row Form</title>", html)
            self.assertNotIn("nh_dd_ins", html)
            self.assertNotIn("/nh-dental", html)
        self.assertEqual(self.client.get("/").location, "/comparison")

    def upload(self, page, source):
        import io

        return self.client.post(f"/{page}/extract-pdf", data={
            "patient_name": "Doe, Jane", "pms_payer": "DD INS", "pms_payer_link": "DD of CA",
            "pdf_source": source, "pdf": (io.BytesIO(b"x"), "Doe, Jane - DD of CA.pdf"),
        })

    def test_upload_takes_only_the_carriers_of_the_page(self):
        reader = mock.Mock(return_value=("text", {"group_name": "Acme"}))
        with mock.patch.object(form, "extract_dd_ins_fields_from_pdf_bytes", reader):
            answer = self.upload("nh-dental", NH_DD_INS)
            self.assertEqual(answer.status_code, 200, answer.data)
            self.assertEqual(answer.get_json()["values"]["group_name"], "Acme")
            self.assertEqual(self.upload("nh-dental", "dd_ins").status_code, 400)
            self.assertEqual(self.upload("imagen-row", NH_DD_INS).status_code, 400)

    def test_process_bv_and_ev(self):
        data = {**complete(), "pdf_source": NH_DD_INS}
        for path, name in (("process", "BV"), ("process-ev", "EV")):
            answer = self.client.post(f"/nh-dental/{path}", data=data)
            self.assertEqual(answer.status_code, 200, answer.data[:200])
            self.assertIn(f"Doe, Jane-DD INS-678-{name}.pdf", answer.headers["Content-Disposition"])

    def test_plan_build_file_on_both_forms(self):
        for page, source in (("nh-dental", NH_DD_INS), ("imagen-row", "dd_ins")):
            html = self.client.get(f"/{page}").get_data(as_text=True)
            self.assertIn('id="plan-build-btn"', html)
            self.assertIn(f"'/{page}/plan-build'", html)
            data = {"patient_name": "Doe, Jane", "pms_payer": "DD INS", "pms_patient_id": "678",
                    "payer_id": "00123", "pdf_source": source}
            answer = self.client.post(f"/{page}/plan-build", data=data)
            self.assertEqual(answer.status_code, 200, answer.data[:200])
            self.assertIn(
                "Doe, Jane-DD INS-678-Plan Build.txt", answer.headers["Content-Disposition"]
            )
            lines = answer.get_data(as_text=True).splitlines()
            self.assertEqual(len(lines), 20)
            self.assertIn("Payer ID#: 00123", lines)
            self.assertIn("Waiting Period Applies:", lines)  # missing stays blank
            self.assertEqual(self.client.post(f"/{page}/plan-build", data={}).status_code, 400)


class DesktopTest(BatchTestCase):
    def test_nh_app_has_its_name_and_only_its_carriers(self):
        session = Session(os.path.join(self.folder, "work"))
        app = create_app(session, lambda kind: "", "0.1.0", edition=editions.NH)
        client, here = app.test_client(), {"base_url": "http://127.0.0.1"}
        client.get("/?key=" + app.config["KEY"], **here)
        html = client.get("/", **here).get_data(as_text=True)
        self.assertIn("<title>NH Dental</title>", html)
        self.assertIn('value="nh_dd_ins"', html)
        self.assertNotIn('value="dd_ins"', html)
        self.assertNotIn("Imagen", html)
        write_excel(self.excel, {"A": [HEADERS, ["Doe, Jane", "", link("Doe, Jane")]]})
        self.add_pdfs("Doe, Jane.pdf")
        data = {"verified_by": "T", "date_verified": "2026-01-02", "excel": self.excel,
                "pdfs": self.pdfs}
        refused = client.post("/start", json={**data, "source": "dd_ins"}, **here)
        self.assertEqual(refused.status_code, 400)
        started = client.post("/start", json={**data, "source": NH_DD_INS}, **here)
        self.assertEqual(started.status_code, 200, started.data)
        self.assertEqual(session.state()["carrier"], "DD INS")
        self.assertEqual(session.rows[0].status, batch.MATCHED)

    def test_the_two_apps_share_nothing_on_the_computer(self):
        one, two = editions.EDITIONS
        self.assertNotEqual(app_folder(one), app_folder(two))
        self.assertTrue(app_folder(one).endswith("ImagenBatch"))  # where it always was
        for edition in editions.EDITIONS:
            self.assertRegex(version(edition), r"^\d+\.\d+\.\d+$")
            self.assertTrue(os.path.isfile(os.path.join(ROOT, "desktop", edition.script)))

    def test_build_files_know_both_apps(self):
        installer = read("desktop/installer.iss")
        workflow = read(".github/workflows/desktop-build.yml")
        guids = re.findall(r'#define AppGuid "(.+)"', installer)
        self.assertEqual(len(set(guids)), 2)
        # Changing this would stop new versions from replacing installed ones.
        self.assertEqual(guids[0], "{{6E0B7B52-5C0B-4B0E-9C64-3B1E7A2F9D41}")
        for edition in editions.EDITIONS:
            self.assertIn(f'AppKey == "{edition.key}"', installer)
            self.assertIn(f'#define AppTitle "{edition.name}"', installer)
            self.assertIn(f'{edition.key} = "desktop/{edition.version_file}"', workflow)
            self.assertIn(f'{edition.key} = "{edition.name}"', workflow)
            self.assertIn(f"dist/{edition.key}-Setup-*.exe", workflow)


if __name__ == "__main__":
    unittest.main()
