import datetime
import io
import re
import tempfile
import os
import sys
import unittest
from unittest import mock

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import imagen_row_form  # noqa: E402


SAMPLE_TEXT = """
Patient Name: Jane Doe
Patient DOB: 01/15/2010
Subscriber Name: John Doe
Subscriber DOB: 03/02/1980
(PMS) Subscriber ID: 12345
(PMS) Payer: Aetna
Appointment Date: 10/06/2026
Provider Name: Dr. Smith
Location: Main Office
(PMS) Patient ID: 67890
"""


class ImagenRowFormHelpersTest(unittest.TestCase):
    def test_extract_fields_from_labeled_text(self):
        found = imagen_row_form.extract_fields_from_text(SAMPLE_TEXT)
        self.assertEqual(found["patient_name"], "Jane Doe")
        self.assertEqual(found["patient_dob"], "01/15/2010")
        self.assertEqual(found["subscriber_name"], "John Doe")
        self.assertEqual(found["subscriber_dob"], "03/02/1980")
        self.assertEqual(found["pms_subscriber_id"], "12345")
        self.assertEqual(found["pms_payer"], "Aetna")
        self.assertEqual(found["appointment_date"], "10/06/2026")
        self.assertEqual(found["provider_name"], "Dr. Smith")
        self.assertEqual(found["location"], "Main Office")
        self.assertEqual(found["pms_patient_id"], "67890")

    def test_fill_missing_does_not_overwrite(self):
        filled, updates = imagen_row_form.fill_missing_fields(
            {
                "patient_name": "Jane Doe",
                "patient_dob": "",
                "exam": "01/2024",
            },
            {"patient_name": "Other", "patient_dob": "01/15/2010"},
        )
        self.assertEqual(filled["patient_name"], "Jane Doe")
        self.assertEqual(filled["patient_dob"], "01/15/2010")
        self.assertEqual(filled["exam"], "01/2024")
        self.assertNotIn("patient_name", updates)
        self.assertEqual(updates["patient_dob"], "01/15/2010")

    def test_extract_maps_labeled_columns_and_skips_procedure_rows(self):
        text = """
Insurance Mailing Address: 123 Main St
Payer ID #: PAYER99
Group Name: Acme Group
Group No. GN-42
Member block Group No: 998877
Provider Network Status: In Network
Coordination of Benefits: Primary
Effective Date of Plan: 01/01/2026
Annual Max Remaining: $1200
Individual Deductible Remaining: $50
Family Deductible Remaining: $100
Does Max Apply to Preventative: No
Missing Tooth Clause? Y/N: Y
FMX/Pano Shared freq? Yes/No: Yes
Perm Molars only?: Yes
Fillings Downgrade(D2391): No
Crowns Downgrade: To metal
Paid at Prep or Seat Date?: Seat
Frequency of D4910 combined with D1110?: Combined
How many quads allowed in one day?: 2
Ortho LTM Remaining: $500
Exam: 01/2024
Prophy: 02/2024
Bitewings: 03/2024
Fluoride: 04/2024
Pano/ FMX: 05/2024
Verified By: Agent Smith
Date Verified: 11/28/2026
Prophy (D1120 or D1110) 100%
Fluoride (D1206) 100%
Bitewings (D0274) 1 per year
Periodic Exams (D0120) 2 per year
"""
        found = imagen_row_form.extract_fields_from_text(text)
        self.assertEqual(found["insurance_mailing_address"], "123 Main St")
        self.assertEqual(found["payer_id"], "PAYER99")
        self.assertEqual(found["group_name"], "Acme Group")
        plan = imagen_row_form.extract_fields_from_text(
            "Plan ID 56910 Group No 00028654 Dental/Medical Dental Plan Type PPO\n"
            "Insurance Plan ID : 99999\n"
        )
        self.assertEqual(plan["plan_id"], "56910")
        self.assertEqual(
            imagen_row_form._plan_id_from_words(
                [
                    {"text": "Plan", "x0": 24, "x1": 40, "top": 80},
                    {"text": "ID", "x0": 43, "x1": 55, "top": 80},
                    {"text": "56910", "x0": 91, "x1": 120, "top": 80},
                    {"text": "Group", "x0": 165, "x1": 190, "top": 80},
                    {"text": "No", "x0": 191, "x1": 205, "top": 80},
                    {"text": "00028654", "x0": 231, "x1": 280, "top": 80},
                ]
            ),
            "56910",
        )
        self.assertEqual(found["group_number"], "GN-42")
        placed = imagen_row_form._group_no_from_words(
            [
                {"text": "Group", "x0": 10, "x1": 42, "top": 100},
                {"text": "No.", "x0": 46, "x1": 64, "top": 101},
                {"text": "554433", "x0": 220, "x1": 270, "top": 100},
            ]
        )
        self.assertEqual(placed, "554433")
        below = imagen_row_form._group_no_from_words(
            [
                {"text": "Group", "x0": 10, "x1": 42, "top": 100},
                {"text": "No", "x0": 46, "x1": 64, "top": 100},
                {"text": "776655", "x0": 40, "x1": 90, "top": 118},
            ]
        )
        self.assertEqual(below, "776655")
        address = imagen_row_form._carrier_column_values(
            [
                [
                    {"text": "Carrier", "x0": 23, "x1": 60, "top": 82},
                    {"text": "Employer", "x0": 308, "x1": 360, "top": 82},
                    {"text": "ID#:", "x0": 23, "x1": 40, "top": 97},
                    {"text": "1537", "x0": 44, "x1": 70, "top": 97},
                    {"text": "UCCI", "x0": 23, "x1": 45, "top": 106},
                    {"text": "INN", "x0": 48, "x1": 70, "top": 106},
                    {"text": "PO", "x0": 23, "x1": 38, "top": 115},
                    {"text": "Box", "x0": 42, "x1": 58, "top": 115},
                    {"text": "69421", "x0": 62, "x1": 95, "top": 115},
                    {"text": "Harrisburg,", "x0": 23, "x1": 70, "top": 124},
                    {"text": "PA", "x0": 74, "x1": 88, "top": 124},
                    {"text": "17106", "x0": 92, "x1": 120, "top": 124},
                    {"text": "800-332-0366", "x0": 23, "x1": 90, "top": 133},
                    {"text": "Annv.Dt.(M/D)", "x0": 23, "x1": 90, "top": 177},
                    {"text": "Comcast/NBC", "x0": 308, "x1": 370, "top": 106},
                ]
            ]
        )
        self.assertEqual(
            address["insurance_mailing_address"],
            "PO Box 69421, Harrisburg, PA 17106",
        )
        self.assertEqual(
            address["carrier_phone"],
            "800-332-0366",
        )
        self.assertEqual(address["pms_payer"], "UCCI INN")
        self.assertEqual(
            imagen_row_form.pms_payer_pdf_notice(
                "DD Michigan", "UCCI INN", imagen_row_form.PDF_SOURCE_DENTICON
            ),
            "DD Michigan insurance is different from actual pdf data",
        )
        self.assertEqual(
            imagen_row_form.pms_payer_pdf_notice(
                "ucci   inn", "UCCI INN", imagen_row_form.PDF_SOURCE_DENTICON
            ),
            "",
        )
        self.assertEqual(
            imagen_row_form.pms_payer_pdf_notice(
                "DD Michigan", "UCCI INN", imagen_row_form.PDF_SOURCE_METLIFE
            ),
            "",
        )
        group_name = imagen_row_form._group_name_from_employer(
            [
                [
                    {"text": "Carrier", "x0": 23, "x1": 60, "top": 82},
                    {"text": "Employer", "x0": 308, "x1": 360, "top": 82},
                    {"text": "ID#:", "x0": 308, "x1": 330, "top": 97},
                    {"text": "2394", "x0": 334, "x1": 360, "top": 97},
                    {"text": "Comcast/NBC", "x0": 308, "x1": 360, "top": 106},
                    {"text": "Universal-", "x0": 364, "x1": 410, "top": 106},
                    {"text": "$2000", "x0": 414, "x1": 450, "top": 106},
                    {"text": "Max", "x0": 454, "x1": 480, "top": 106},
                    {"text": ",", "x0": 308, "x1": 312, "top": 124},
                ]
            ]
        )
        self.assertEqual(group_name, "Comcast/NBC Universal")
        filled, updates = imagen_row_form.fill_missing_fields(
            {"pms_payer": "DD Michigan"},
            {"carrier_phone": address["carrier_phone"]},
        )
        self.assertEqual(filled["insurance_company_phone"], "DD Michigan, 800-332-0366")
        self.assertEqual(updates["insurance_company_phone"], "DD Michigan, 800-332-0366")
        self.assertEqual(
            imagen_row_form._anniversary_year_label("01/01"),
            "01/01 - 12/31",
        )
        self.assertEqual(
            imagen_row_form._anniversary_from_text(
                "Annv.Dt.(M/D) 01/01 Effective Date"
            ),
            "01/01 - 12/31",
        )
        self.assertEqual(
            imagen_row_form._anniversary_from_words(
                [
                    [
                        {"text": "Annv.Dt.(M/D)", "x0": 24, "x1": 88, "top": 177.5},
                        {"text": "01/01", "x0": 91, "x1": 120, "top": 177.8},
                        {"text": "Effective", "x0": 165, "x1": 200, "top": 178},
                    ]
                ]
            ),
            "01/01 - 12/31",
        )
        self.assertEqual(
            imagen_row_form._plan_maximum_from_text(
                "Plan Ortho Maximum $2,000.00\nPlan Maximum $2,000.00 $99,999.00"
            ),
            "$2,000.00",
        )
        self.assertEqual(
            imagen_row_form._plan_maximum_from_words(
                [
                    [
                        {"text": "Individual", "x0": 194, "x1": 240, "top": 239},
                        {"text": "Family", "x0": 286, "x1": 320, "top": 239},
                        {"text": "Plan", "x0": 20, "x1": 38, "top": 257},
                        {"text": "Maximum", "x0": 39, "x1": 80, "top": 257},
                        {"text": "$2,000.00", "x0": 194, "x1": 240, "top": 257},
                        {"text": "$99,999.00", "x0": 286, "x1": 340, "top": 257},
                        {"text": "Plan", "x0": 20, "x1": 38, "top": 293},
                        {"text": "Ortho", "x0": 39, "x1": 62, "top": 293},
                        {"text": "Maximum", "x0": 63, "x1": 110, "top": 293},
                        {"text": "$2,000.00", "x0": 194, "x1": 240, "top": 293},
                    ]
                ]
            ),
            "$2,000.00",
        )
        ortho_pages = [
            [
                {"text": "Individual", "x0": 194, "x1": 240, "top": 239},
                {"text": "Family", "x0": 286, "x1": 320, "top": 239},
                {"text": "Plan", "x0": 20, "x1": 38, "top": 257},
                {"text": "Maximum", "x0": 39, "x1": 80, "top": 257},
                {"text": "$2,000.00", "x0": 194, "x1": 240, "top": 257},
                {"text": "$99,999.00", "x0": 286, "x1": 340, "top": 257},
                {"text": "Plan", "x0": 20, "x1": 38, "top": 293},
                {"text": "Ortho", "x0": 39, "x1": 62, "top": 293},
                {"text": "Maximum", "x0": 63, "x1": 110, "top": 293},
                {"text": "$1,500.00", "x0": 194, "x1": 240, "top": 293},
                {"text": "$3,000.00", "x0": 286, "x1": 340, "top": 293},
            ]
        ]
        self.assertEqual(
            imagen_row_form._plan_ortho_maximum_from_words(ortho_pages),
            "$1,500.00",
        )
        self.assertEqual(
            imagen_row_form._plan_maximum_from_words(ortho_pages),
            "$2,000.00",
        )
        self.assertEqual(
            imagen_row_form._plan_deductible_from_text(
                "Plan Deductible $50.00 $100.00"
            ),
            "$50.00",
        )
        self.assertEqual(
            imagen_row_form._plan_deductible_from_words(
                [
                    [
                        {"text": "Individual", "x0": 194, "x1": 240, "top": 239},
                        {"text": "Family", "x0": 286, "x1": 320, "top": 239},
                        {"text": "Plan", "x0": 20, "x1": 38, "top": 275},
                        {"text": "Deductible", "x0": 39, "x1": 90, "top": 275},
                        {"text": "$50.00", "x0": 194, "x1": 240, "top": 275},
                        {"text": "$100.00", "x0": 286, "x1": 330, "top": 275},
                    ]
                ]
            ),
            "$50.00",
        )
        self.assertEqual(
            imagen_row_form._plan_deductible_from_words(
                [
                    [
                        {"text": "Individual", "x0": 194, "x1": 240, "top": 239},
                        {"text": "Family", "x0": 286, "x1": 320, "top": 239},
                        {"text": "Plan", "x0": 20, "x1": 38, "top": 275},
                        {"text": "Deductible", "x0": 39, "x1": 90, "top": 275},
                        {"text": "$50.00", "x0": 194, "x1": 240, "top": 275},
                        {"text": "$100.00", "x0": 286, "x1": 330, "top": 275},
                    ]
                ],
                column="family",
            ),
            "$100.00",
        )
        self.assertEqual(
            imagen_row_form._deductible_applies_categories(
                [
                    [
                        {"text": "Category", "x0": 20, "x1": 55, "top": 353},
                        {"text": "Ded.", "x0": 176, "x1": 194, "top": 353},
                        {"text": "Waived", "x0": 196, "x1": 224, "top": 353},
                        {"text": "Diagnostic", "x0": 20, "x1": 57, "top": 377},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 377},
                        {"text": "Preventive", "x0": 20, "x1": 58, "top": 487},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 487},
                        {"text": "Restorative", "x0": 20, "x1": 61, "top": 553},
                        {"text": "NO", "x0": 176, "x1": 188, "top": 553},
                        {"text": "Restorative:", "x0": 20, "x1": 63, "top": 597},
                        {"text": "Crowns", "x0": 66, "x1": 95, "top": 597},
                        {"text": "NO", "x0": 176, "x1": 188, "top": 597},
                        {"text": "Code", "x0": 20, "x1": 40, "top": 620},
                        {"text": "Ded.", "x0": 176, "x1": 190, "top": 620},
                        {"text": "Waived", "x0": 192, "x1": 215, "top": 620},
                        {"text": "Frequency", "x0": 280, "x1": 320, "top": 620},
                        {"text": "Limitation", "x0": 324, "x1": 370, "top": 620},
                        {"text": "*", "x0": 20, "x1": 26, "top": 640},
                        {"text": "D7953", "x0": 30, "x1": 55, "top": 640},
                        {"text": "-", "x0": 58, "x1": 64, "top": 640},
                        {"text": "Bone", "x0": 68, "x1": 90, "top": 640},
                        {"text": "NO", "x0": 176, "x1": 188, "top": 640},
                        {"text": "Orthodontics", "x0": 20, "x1": 65, "top": 660},
                        {"text": "NO", "x0": 176, "x1": 188, "top": 660},
                        {"text": "NO", "x0": 283, "x1": 296, "top": 660},
                        {"text": "Frequency", "x0": 20, "x1": 60, "top": 700},
                        {"text": "Limitation", "x0": 64, "x1": 110, "top": 700},
                    ]
                ]
            ),
            "Restorative, Restorative: Crowns, Orthodontics",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                [
                    [
                        {"text": "Category", "x0": 20, "x1": 55, "top": 353},
                        {"text": "Ded.", "x0": 176, "x1": 194, "top": 353},
                        {"text": "Waived", "x0": 196, "x1": 224, "top": 353},
                        {"text": "%Coverage", "x0": 236, "x1": 280, "top": 353},
                        {"text": "Frequency", "x0": 284, "x1": 330, "top": 353},
                        {"text": "Diagnostic", "x0": 20, "x1": 57, "top": 377},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 377},
                        {"text": "100", "x0": 264, "x1": 278, "top": 377},
                        {"text": "Twice", "x0": 284, "x1": 306, "top": 377},
                        {"text": "Diagnostic:", "x0": 20, "x1": 60, "top": 399},
                        {"text": "Limited", "x0": 62, "x1": 88, "top": 399},
                        {"text": "Exam", "x0": 90, "x1": 112, "top": 399},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 399},
                        {"text": "80", "x0": 264, "x1": 274, "top": 399},
                        {"text": "Preventive", "x0": 20, "x1": 58, "top": 487},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 487},
                        {"text": "90", "x0": 264, "x1": 274, "top": 487},
                        {"text": "Restorative", "x0": 20, "x1": 61, "top": 553},
                        {"text": "NO", "x0": 176, "x1": 188, "top": 553},
                        {"text": "85", "x0": 268, "x1": 278, "top": 553},
                        {"text": "Restorative:", "x0": 20, "x1": 63, "top": 597},
                        {"text": "Crowns", "x0": 66, "x1": 95, "top": 597},
                        {"text": "NO", "x0": 176, "x1": 188, "top": 597},
                        {"text": "70", "x0": 268, "x1": 278, "top": 597},
                    ]
                ],
                "Diagnostic",
            ),
            "100",
        )
        self.assertEqual(
            imagen_row_form._frequency_limitation_for_category(
                [
                    [
                        {"text": "Category", "x0": 20, "x1": 55, "top": 353},
                        {"text": "Ded.", "x0": 176, "x1": 194, "top": 353},
                        {"text": "Waived", "x0": 196, "x1": 224, "top": 353},
                        {"text": "Frequency", "x0": 284, "x1": 330, "top": 353},
                        {"text": "Age", "x0": 375, "x1": 390, "top": 353},
                        {"text": "Diagnostic", "x0": 20, "x1": 57, "top": 377},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 377},
                        {"text": "100", "x0": 264, "x1": 278, "top": 377},
                        {"text": "Twice", "x0": 284, "x1": 305, "top": 377},
                        {"text": "per", "x0": 307, "x1": 318, "top": 377},
                        {"text": "Benefit", "x0": 320, "x1": 350, "top": 377},
                        {"text": "Year", "x0": 284, "x1": 305, "top": 386},
                        {"text": "Diagnostic:", "x0": 20, "x1": 60, "top": 399},
                        {"text": "Limited", "x0": 62, "x1": 88, "top": 399},
                        {"text": "Exam", "x0": 90, "x1": 112, "top": 399},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 399},
                        {"text": "Other", "x0": 284, "x1": 305, "top": 399},
                    ]
                ],
                "Diagnostic",
            ),
            "Twice per Benefit Year",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                [
                    [
                        {"text": "Category", "x0": 20, "x1": 55, "top": 353},
                        {"text": "Ded.", "x0": 176, "x1": 194, "top": 353},
                        {"text": "Waived", "x0": 196, "x1": 224, "top": 353},
                        {"text": "%Coverage", "x0": 236, "x1": 280, "top": 353},
                        {"text": "Frequency", "x0": 284, "x1": 330, "top": 353},
                        {"text": "Diagnostic", "x0": 20, "x1": 57, "top": 377},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 377},
                        {"text": "90", "x0": 264, "x1": 274, "top": 377},
                        {"text": "Diagnostic:", "x0": 20, "x1": 60, "top": 399},
                        {"text": "Limited", "x0": 62, "x1": 88, "top": 399},
                        {"text": "Exam", "x0": 90, "x1": 112, "top": 399},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 399},
                        {"text": "100", "x0": 264, "x1": 278, "top": 399},
                    ]
                ],
                "Diagnostic: Limited Exam",
            ),
            "100",
        )
        self.assertEqual(
            imagen_row_form._frequency_limitation_for_category(
                [
                    [
                        {"text": "Category", "x0": 20, "x1": 55, "top": 353},
                        {"text": "Ded.", "x0": 176, "x1": 194, "top": 353},
                        {"text": "Waived", "x0": 196, "x1": 224, "top": 353},
                        {"text": "Frequency", "x0": 284, "x1": 330, "top": 353},
                        {"text": "Age", "x0": 375, "x1": 390, "top": 353},
                        {"text": "Diagnostic", "x0": 20, "x1": 57, "top": 377},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 377},
                        {"text": "Twice", "x0": 284, "x1": 305, "top": 377},
                        {"text": "per", "x0": 307, "x1": 318, "top": 377},
                        {"text": "Benefit", "x0": 320, "x1": 350, "top": 377},
                        {"text": "Diagnostic:", "x0": 20, "x1": 60, "top": 399},
                        {"text": "Limited", "x0": 62, "x1": 88, "top": 399},
                        {"text": "Exam", "x0": 90, "x1": 112, "top": 399},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 399},
                        {"text": "Other", "x0": 284, "x1": 305, "top": 399},
                        {"text": "-", "x0": 306, "x1": 310, "top": 399},
                        {"text": "See", "x0": 311, "x1": 324, "top": 399},
                        {"text": "plan", "x0": 327, "x1": 345, "top": 399},
                        {"text": "notes", "x0": 284, "x1": 305, "top": 408},
                        {"text": "Diagnostic:", "x0": 20, "x1": 60, "top": 421},
                        {"text": "Xray", "x0": 62, "x1": 80, "top": 421},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 421},
                        {"text": "Once", "x0": 284, "x1": 305, "top": 421},
                    ]
                ],
                "Diagnostic: Limited Exam",
            ),
            "Other - See plan notes",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                [
                    [
                        {"text": "Category", "x0": 20, "x1": 55, "top": 353},
                        {"text": "Ded.", "x0": 176, "x1": 194, "top": 353},
                        {"text": "Waived", "x0": 196, "x1": 224, "top": 353},
                        {"text": "%Coverage", "x0": 236, "x1": 280, "top": 353},
                        {"text": "Frequency", "x0": 284, "x1": 330, "top": 353},
                        {"text": "Diagnostic", "x0": 20, "x1": 57, "top": 377},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 377},
                        {"text": "90", "x0": 264, "x1": 274, "top": 377},
                        {"text": "Diagnostic:", "x0": 20, "x1": 60, "top": 421},
                        {"text": "Xray", "x0": 62, "x1": 80, "top": 421},
                        {"text": "-", "x0": 82, "x1": 86, "top": 421},
                        {"text": "FMX/Pano", "x0": 88, "x1": 130, "top": 421},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 421},
                        {"text": "100", "x0": 264, "x1": 278, "top": 421},
                        {"text": "Diagnostic:", "x0": 20, "x1": 60, "top": 443},
                        {"text": "Xray", "x0": 62, "x1": 80, "top": 443},
                        {"text": "-", "x0": 82, "x1": 86, "top": 443},
                        {"text": "PA", "x0": 88, "x1": 100, "top": 443},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 443},
                        {"text": "80", "x0": 264, "x1": 274, "top": 443},
                    ]
                ],
                "Diagnostic: Xray - FMX/Pano",
            ),
            "100",
        )
        self.assertEqual(
            imagen_row_form._frequency_limitation_for_category(
                [
                    [
                        {"text": "Category", "x0": 20, "x1": 55, "top": 353},
                        {"text": "Ded.", "x0": 176, "x1": 194, "top": 353},
                        {"text": "Waived", "x0": 196, "x1": 224, "top": 353},
                        {"text": "Frequency", "x0": 284, "x1": 330, "top": 353},
                        {"text": "Age", "x0": 375, "x1": 390, "top": 353},
                        {"text": "Diagnostic:", "x0": 20, "x1": 60, "top": 421},
                        {"text": "Xray", "x0": 62, "x1": 80, "top": 421},
                        {"text": "-", "x0": 82, "x1": 86, "top": 421},
                        {"text": "FMX/Pano", "x0": 88, "x1": 130, "top": 421},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 421},
                        {"text": "Once", "x0": 284, "x1": 305, "top": 421},
                        {"text": "per", "x0": 307, "x1": 320, "top": 421},
                        {"text": "60", "x0": 322, "x1": 332, "top": 421},
                        {"text": "Month", "x0": 334, "x1": 360, "top": 421},
                        {"text": "of", "x0": 284, "x1": 292, "top": 430},
                        {"text": "Date", "x0": 294, "x1": 312, "top": 430},
                        {"text": "of", "x0": 314, "x1": 322, "top": 430},
                        {"text": "Service", "x0": 324, "x1": 355, "top": 430},
                        {"text": "Diagnostic:", "x0": 20, "x1": 60, "top": 443},
                        {"text": "Xray", "x0": 62, "x1": 80, "top": 443},
                        {"text": "PA", "x0": 88, "x1": 100, "top": 443},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 443},
                        {"text": "Four", "x0": 284, "x1": 305, "top": 443},
                    ]
                ],
                "Diagnostic: Xray - FMX/Pano",
            ),
            "Once per 60 Month of Date of Service",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                [
                    [
                        {"text": "Category", "x0": 20, "x1": 55, "top": 353},
                        {"text": "Ded.", "x0": 176, "x1": 194, "top": 353},
                        {"text": "Waived", "x0": 196, "x1": 224, "top": 353},
                        {"text": "%Coverage", "x0": 236, "x1": 280, "top": 353},
                        {"text": "Frequency", "x0": 284, "x1": 330, "top": 353},
                        {"text": "Diagnostic:", "x0": 20, "x1": 60, "top": 421},
                        {"text": "Xray", "x0": 62, "x1": 80, "top": 421},
                        {"text": "-", "x0": 82, "x1": 86, "top": 421},
                        {"text": "FMX/Pano", "x0": 88, "x1": 130, "top": 421},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 421},
                        {"text": "90", "x0": 264, "x1": 274, "top": 421},
                        {"text": "Diagnostic:", "x0": 20, "x1": 60, "top": 443},
                        {"text": "Xray", "x0": 62, "x1": 80, "top": 443},
                        {"text": "-", "x0": 82, "x1": 86, "top": 443},
                        {"text": "PA", "x0": 88, "x1": 100, "top": 443},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 443},
                        {"text": "100", "x0": 264, "x1": 278, "top": 443},
                    ]
                ],
                "Diagnostic: Xray - PA",
            ),
            "100",
        )
        self.assertEqual(
            imagen_row_form._frequency_limitation_for_category(
                [
                    [
                        {"text": "Category", "x0": 20, "x1": 55, "top": 353},
                        {"text": "Ded.", "x0": 176, "x1": 194, "top": 353},
                        {"text": "Waived", "x0": 196, "x1": 224, "top": 353},
                        {"text": "Frequency", "x0": 284, "x1": 330, "top": 353},
                        {"text": "Age", "x0": 375, "x1": 390, "top": 353},
                        {"text": "Diagnostic:", "x0": 20, "x1": 60, "top": 443},
                        {"text": "Xray", "x0": 62, "x1": 80, "top": 443},
                        {"text": "-", "x0": 82, "x1": 86, "top": 443},
                        {"text": "PA", "x0": 88, "x1": 100, "top": 443},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 443},
                        {"text": "Four", "x0": 284, "x1": 302, "top": 443},
                        {"text": "per", "x0": 304, "x1": 316, "top": 443},
                        {"text": "Benefit", "x0": 318, "x1": 350, "top": 443},
                        {"text": "Year", "x0": 284, "x1": 305, "top": 452},
                        {"text": "Diagnostic:", "x0": 20, "x1": 60, "top": 465},
                        {"text": "Xray", "x0": 62, "x1": 80, "top": 465},
                        {"text": "BWX", "x0": 88, "x1": 110, "top": 465},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 465},
                        {"text": "Twice", "x0": 284, "x1": 305, "top": 465},
                    ]
                ],
                "Diagnostic: Xray - PA",
            ),
            "Four per Benefit Year",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                [
                    [
                        {"text": "Category", "x0": 20, "x1": 55, "top": 353},
                        {"text": "Ded.", "x0": 176, "x1": 194, "top": 353},
                        {"text": "Waived", "x0": 196, "x1": 224, "top": 353},
                        {"text": "%Coverage", "x0": 236, "x1": 280, "top": 353},
                        {"text": "Frequency", "x0": 284, "x1": 330, "top": 353},
                        {"text": "Diagnostic:", "x0": 20, "x1": 60, "top": 443},
                        {"text": "Xray", "x0": 62, "x1": 80, "top": 443},
                        {"text": "-", "x0": 82, "x1": 86, "top": 443},
                        {"text": "PA", "x0": 88, "x1": 100, "top": 443},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 443},
                        {"text": "80", "x0": 264, "x1": 274, "top": 443},
                        {"text": "Diagnostic:", "x0": 20, "x1": 60, "top": 465},
                        {"text": "Xray", "x0": 62, "x1": 80, "top": 465},
                        {"text": "-", "x0": 82, "x1": 86, "top": 465},
                        {"text": "BWX", "x0": 88, "x1": 110, "top": 465},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 465},
                        {"text": "100", "x0": 264, "x1": 278, "top": 465},
                    ]
                ],
                "Diagnostic: Xray - BWX",
            ),
            "100",
        )
        self.assertEqual(
            imagen_row_form._frequency_limitation_for_category(
                [
                    [
                        {"text": "Category", "x0": 20, "x1": 55, "top": 353},
                        {"text": "Ded.", "x0": 176, "x1": 194, "top": 353},
                        {"text": "Waived", "x0": 196, "x1": 224, "top": 353},
                        {"text": "Frequency", "x0": 284, "x1": 330, "top": 353},
                        {"text": "Age", "x0": 375, "x1": 390, "top": 353},
                        {"text": "Diagnostic:", "x0": 20, "x1": 60, "top": 465},
                        {"text": "Xray", "x0": 62, "x1": 80, "top": 465},
                        {"text": "-", "x0": 82, "x1": 86, "top": 465},
                        {"text": "BWX", "x0": 88, "x1": 110, "top": 465},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 465},
                        {"text": "Twice", "x0": 284, "x1": 305, "top": 465},
                        {"text": "per", "x0": 307, "x1": 318, "top": 465},
                        {"text": "Benefit", "x0": 320, "x1": 350, "top": 465},
                        {"text": "19", "x0": 492, "x1": 502, "top": 465},
                        {"text": "Year", "x0": 284, "x1": 305, "top": 474},
                        {"text": "Preventive", "x0": 20, "x1": 58, "top": 487},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 487},
                        {"text": "Twice", "x0": 284, "x1": 305, "top": 487},
                    ]
                ],
                "Diagnostic: Xray - BWX",
            ),
            "Twice per Benefit Year",
        )
        self.assertEqual(
            imagen_row_form._frequency_limitation_for_category(
                [
                    [
                        {"text": "Category", "x0": 20, "x1": 55, "top": 353},
                        {"text": "Ded.", "x0": 176, "x1": 194, "top": 353},
                        {"text": "Waived", "x0": 196, "x1": 224, "top": 353},
                        {"text": "Frequency", "x0": 284, "x1": 330, "top": 353},
                        {"text": "Age", "x0": 375, "x1": 390, "top": 353},
                        {"text": "Preventive", "x0": 20, "x1": 58, "top": 487},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 487},
                        {"text": "Twice", "x0": 284, "x1": 305, "top": 487},
                        {"text": "per", "x0": 307, "x1": 318, "top": 487},
                        {"text": "Benefit", "x0": 320, "x1": 350, "top": 487},
                        {"text": "Year", "x0": 284, "x1": 305, "top": 496},
                        {"text": "Preventive:", "x0": 20, "x1": 60, "top": 509},
                        {"text": "Fluoride", "x0": 62, "x1": 95, "top": 509},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 509},
                        {"text": "Other", "x0": 284, "x1": 305, "top": 509},
                    ]
                ],
                "Preventive",
            ),
            "Twice per Benefit Year",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                [
                    [
                        {"text": "Category", "x0": 20, "x1": 55, "top": 353},
                        {"text": "Ded.", "x0": 176, "x1": 194, "top": 353},
                        {"text": "Waived", "x0": 196, "x1": 224, "top": 353},
                        {"text": "%Coverage", "x0": 236, "x1": 280, "top": 353},
                        {"text": "Frequency", "x0": 284, "x1": 330, "top": 353},
                        {"text": "Preventive", "x0": 20, "x1": 58, "top": 487},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 487},
                        {"text": "100", "x0": 264, "x1": 278, "top": 487},
                        {"text": "Preventive:", "x0": 20, "x1": 60, "top": 509},
                        {"text": "Fluoride", "x0": 62, "x1": 95, "top": 509},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 509},
                        {"text": "0", "x0": 273, "x1": 280, "top": 509},
                    ]
                ],
                "Preventive",
            ),
            "100",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                [
                    [
                        {"text": "Category", "x0": 20, "x1": 55, "top": 353},
                        {"text": "Ded.", "x0": 176, "x1": 194, "top": 353},
                        {"text": "Waived", "x0": 196, "x1": 224, "top": 353},
                        {"text": "%Coverage", "x0": 236, "x1": 280, "top": 353},
                        {"text": "Frequency", "x0": 284, "x1": 330, "top": 353},
                        {"text": "Preventive", "x0": 20, "x1": 58, "top": 487},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 487},
                        {"text": "100", "x0": 264, "x1": 278, "top": 487},
                        {"text": "Preventive:", "x0": 20, "x1": 60, "top": 509},
                        {"text": "Fluoride", "x0": 62, "x1": 95, "top": 509},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 509},
                        {"text": "0", "x0": 273, "x1": 280, "top": 509},
                    ]
                ],
                "Preventive: Fluoride",
            ),
            "0",
        )
        self.assertEqual(
            imagen_row_form._frequency_limitation_for_category(
                [
                    [
                        {"text": "Category", "x0": 20, "x1": 55, "top": 353},
                        {"text": "Ded.", "x0": 176, "x1": 194, "top": 353},
                        {"text": "Waived", "x0": 196, "x1": 224, "top": 353},
                        {"text": "Frequency", "x0": 284, "x1": 330, "top": 353},
                        {"text": "Age", "x0": 375, "x1": 390, "top": 353},
                        {"text": "Preventive:", "x0": 20, "x1": 60, "top": 509},
                        {"text": "Fluoride", "x0": 62, "x1": 95, "top": 509},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 509},
                        {"text": "Other", "x0": 284, "x1": 305, "top": 509},
                        {"text": "-", "x0": 306, "x1": 310, "top": 509},
                        {"text": "See", "x0": 311, "x1": 324, "top": 509},
                        {"text": "plan", "x0": 327, "x1": 345, "top": 509},
                        {"text": "notes", "x0": 284, "x1": 305, "top": 518},
                    ]
                ],
                "Preventive: Fluoride",
            ),
            "Other - See plan notes",
        )
        self.assertEqual(
            imagen_row_form._limitation_text_for_form("Other - See plan notes"),
            "",
        )
        self.assertEqual(
            imagen_row_form._limitation_text_for_form("Other - See plan notes"),
            "",
        )
        self.assertEqual(
            imagen_row_form._limitation_text_for_form("Twice per Benefit Year"),
            "Twice per Benefit Year",
        )
        filled, updates = imagen_row_form.fill_missing_fields(
            {"prophy_limitations": "Other - See plan notes"},
            {"prophy_limitations": "Other - See plan notes"},
        )
        self.assertEqual(filled["prophy_limitations"], "")
        self.assertNotIn("prophy_limitations", updates)
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                [
                    [
                        {"text": "Category", "x0": 20, "x1": 55, "top": 353},
                        {"text": "Ded.", "x0": 176, "x1": 194, "top": 353},
                        {"text": "Waived", "x0": 196, "x1": 224, "top": 353},
                        {"text": "%Coverage", "x0": 236, "x1": 280, "top": 353},
                        {"text": "Frequency", "x0": 284, "x1": 330, "top": 353},
                        {"text": "Restorative", "x0": 20, "x1": 61, "top": 553},
                        {"text": "NO", "x0": 176, "x1": 188, "top": 553},
                        {"text": "85", "x0": 268, "x1": 278, "top": 553},
                        {"text": "Restorative:", "x0": 20, "x1": 63, "top": 597},
                        {"text": "Crowns", "x0": 66, "x1": 95, "top": 597},
                        {"text": "NO", "x0": 176, "x1": 188, "top": 597},
                        {"text": "70", "x0": 268, "x1": 278, "top": 597},
                    ]
                ],
                "Restorative",
            ),
            "85",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                [
                    [
                        {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                        {"text": "Ded.", "x0": 176, "x1": 194, "top": 10},
                        {"text": "Waived", "x0": 196, "x1": 224, "top": 10},
                        {"text": "%Coverage", "x0": 236, "x1": 280, "top": 10},
                        {"text": "Frequency", "x0": 284, "x1": 330, "top": 10},
                        {"text": "Prosth,", "x0": 20, "x1": 45, "top": 39},
                        {"text": "Removable:", "x0": 48, "x1": 90, "top": 39},
                        {"text": "Dentures/Partials", "x0": 92, "x1": 160, "top": 39},
                        {"text": "NO", "x0": 176, "x1": 188, "top": 39},
                        {"text": "70", "x0": 268, "x1": 278, "top": 39},
                        {"text": "Prosth,", "x0": 20, "x1": 45, "top": 61},
                        {"text": "Fixed:", "x0": 48, "x1": 70, "top": 61},
                        {"text": "Bridge", "x0": 72, "x1": 100, "top": 61},
                        {"text": "NO", "x0": 176, "x1": 188, "top": 61},
                        {"text": "50", "x0": 268, "x1": 278, "top": 61},
                    ]
                ],
                "Prosth, Removable: Dentures/Partials",
            ),
            "70",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                [
                    [
                        {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                        {"text": "Ded.", "x0": 176, "x1": 194, "top": 10},
                        {"text": "Waived", "x0": 196, "x1": 224, "top": 10},
                        {"text": "%Coverage", "x0": 236, "x1": 280, "top": 10},
                        {"text": "Frequency", "x0": 284, "x1": 330, "top": 10},
                        {"text": "Endodontics", "x0": 20, "x1": 64, "top": 641},
                        {"text": "NO", "x0": 176, "x1": 188, "top": 641},
                        {"text": "85", "x0": 268, "x1": 278, "top": 641},
                        {"text": "Periodontics", "x0": 20, "x1": 64, "top": 659},
                        {"text": "NO", "x0": 176, "x1": 188, "top": 659},
                        {"text": "70", "x0": 268, "x1": 278, "top": 659},
                    ]
                ],
                "Endodontics",
            ),
            "85",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                [
                    [
                        {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                        {"text": "Ded.", "x0": 176, "x1": 194, "top": 10},
                        {"text": "Waived", "x0": 196, "x1": 224, "top": 10},
                        {"text": "%Coverage", "x0": 236, "x1": 280, "top": 10},
                        {"text": "Frequency", "x0": 284, "x1": 330, "top": 10},
                        {"text": "Periodontics", "x0": 20, "x1": 64, "top": 659},
                        {"text": "NO", "x0": 176, "x1": 188, "top": 659},
                        {"text": "70", "x0": 268, "x1": 278, "top": 659},
                        {"text": "Periodontics:", "x0": 20, "x1": 66, "top": 681},
                        {"text": "Debridement", "x0": 68, "x1": 120, "top": 681},
                        {"text": "NO", "x0": 176, "x1": 188, "top": 681},
                        {"text": "85", "x0": 268, "x1": 278, "top": 681},
                    ]
                ],
                "Periodontics",
            ),
            "70",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                [
                    [
                        {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                        {"text": "Ded.", "x0": 176, "x1": 194, "top": 10},
                        {"text": "Waived", "x0": 196, "x1": 224, "top": 10},
                        {"text": "%Coverage", "x0": 236, "x1": 280, "top": 10},
                        {"text": "Frequency", "x0": 284, "x1": 330, "top": 10},
                        {"text": "Oral", "x0": 20, "x1": 35, "top": 171},
                        {"text": "Surgery:", "x0": 37, "x1": 68, "top": 171},
                        {"text": "Simple", "x0": 70, "x1": 100, "top": 171},
                        {"text": "NO", "x0": 176, "x1": 188, "top": 171},
                        {"text": "85", "x0": 268, "x1": 278, "top": 171},
                        {"text": "Oral", "x0": 20, "x1": 35, "top": 189},
                        {"text": "Surgery:", "x0": 37, "x1": 68, "top": 189},
                        {"text": "Surgical", "x0": 70, "x1": 105, "top": 189},
                        {"text": "NO", "x0": 176, "x1": 188, "top": 189},
                        {"text": "80", "x0": 268, "x1": 278, "top": 189},
                    ]
                ],
                "Oral Surgery: Simple",
            ),
            "85",
        )
        self.assertEqual(
            imagen_row_form._waiting_period_entries(
                [
                    [
                        {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                        {"text": "Ded.", "x0": 176, "x1": 194, "top": 10},
                        {"text": "Waived", "x0": 196, "x1": 224, "top": 10},
                        {"text": "Waiting", "x0": 536, "x1": 565, "top": 10},
                        {"text": "Period", "x0": 567, "x1": 592, "top": 10},
                        {"text": "Diagnostic", "x0": 20, "x1": 57, "top": 40},
                        {"text": "YES", "x0": 176, "x1": 192, "top": 40},
                        {"text": "0", "x0": 587, "x1": 594, "top": 40},
                        {"text": "Restorative", "x0": 20, "x1": 61, "top": 60},
                        {"text": "NO", "x0": 176, "x1": 188, "top": 60},
                        {"text": "6", "x0": 587, "x1": 594, "top": 60},
                        {"text": "Restorative:", "x0": 20, "x1": 63, "top": 80},
                        {"text": "Crowns", "x0": 66, "x1": 95, "top": 80},
                        {"text": "NO", "x0": 176, "x1": 188, "top": 80},
                        {"text": "12", "x0": 582, "x1": 594, "top": 80},
                        {"text": "*", "x0": 20, "x1": 26, "top": 100},
                        {"text": "D7953", "x0": 30, "x1": 55, "top": 100},
                        {"text": "NO", "x0": 176, "x1": 188, "top": 100},
                        {"text": "24", "x0": 582, "x1": 594, "top": 100},
                    ]
                ]
            ),
            "Restorative - 6 (Months), Restorative: Crowns - 12 (Months)",
        )
        self.assertEqual(found["provider_network_status"], "In Network")
        self.assertEqual(found["coordination_of_benefits"], "Primary")
        self.assertEqual(found["effective_date_of_plan"], "01/01/2026")
        self.assertEqual(found["annual_max_remaining"], "$1200")
        self.assertEqual(found["individual_deductible_met"], "$50")
        self.assertEqual(found["family_deductible_met"], "$100")
        self.assertNotIn("preventative_subject_to_annual_max", found)
        self.assertEqual(found["missing_tooth_clause"], "Y")
        self.assertEqual(found["fmx_pano_shared_freq"], "Yes")
        self.assertNotIn("perm_molars_only", found)
        self.assertNotIn("downgrades_posterior_composites", found)
        self.assertEqual(found["crowns_downgrade"], "To metal")
        self.assertNotIn("paid_at_prep_or_seat", found)
        self.assertNotIn("frequency_d4910_d1110", found)
        self.assertNotIn("quads_allowed_one_day", found)
        self.assertEqual(found["ortho_ltm_remaining"], "$500")
        for key in imagen_row_form.HISTORY_MANUAL_FIELD_KEYS:
            self.assertNotIn(key, found)

        filled, updates = imagen_row_form.fill_missing_fields(
            {"group_name": "Keep Group", "exam": ""},
            dict(found, exam="01/2024", prophy="02/2024"),
        )
        self.assertEqual(filled["group_name"], "Keep Group")
        self.assertNotIn("group_name", updates)
        self.assertEqual(filled["exam"], "01/2024")
        self.assertEqual(updates["exam"], "01/2024")
        self.assertEqual(filled["prophy"], "02/2024")
        self.assertEqual(updates["prophy"], "02/2024")
        self.assertEqual(filled["ortho_ltm_remaining"], "$500")
        self.assertEqual(updates["ortho_ltm_remaining"], "$500")

    def test_pas_plan_note_creates_a_text_field(self):
        see_notes = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 10},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 10},
                {"text": "%Coverage", "x0": 236, "x1": 280, "top": 10},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 10},
                {"text": "Diagnostic:", "x0": 20, "x1": 60, "top": 40},
                {"text": "Xray", "x0": 62, "x1": 80, "top": 40},
                {"text": "-", "x0": 82, "x1": 86, "top": 40},
                {"text": "PA", "x0": 88, "x1": 100, "top": 40},
                {"text": "YES", "x0": 176, "x1": 192, "top": 40},
                {"text": "100", "x0": 264, "x1": 278, "top": 40},
                {"text": "Other", "x0": 284, "x1": 305, "top": 40},
                {"text": "-", "x0": 307, "x1": 312, "top": 40},
                {"text": "See", "x0": 314, "x1": 328, "top": 40},
                {"text": "plan", "x0": 330, "x1": 348, "top": 40},
                {"text": "notes", "x0": 350, "x1": 370, "top": 40},
            ]
        ]
        fields = imagen_row_form.plan_note_form_fields(see_notes)
        self.assertEqual(
            [item["field"] for item in fields],
            [
                "pas_d0220_limitations",
                "bone_graft_d7953_limitations",
                "bone_graft_d7953",
            ],
        )
        self.assertEqual(fields[0]["label"], "D0220: PAs Limitations")
        see_notes[0][10] = {"text": "0", "x0": 272, "x1": 280, "top": 40}
        self.assertEqual(
            [item["field"] for item in imagen_row_form.plan_note_form_fields(see_notes)],
            ["bone_graft_d7953_limitations", "bone_graft_d7953"],
        )

    def test_plan_note_fields_follow_the_uploaded_pdf(self):
        pages = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 10},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 10},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 10},
                {"text": "Age", "x0": 375, "x1": 390, "top": 10},
                {"text": "Diagnostic:", "x0": 20, "x1": 60, "top": 40},
                {"text": "Limited", "x0": 62, "x1": 90, "top": 40},
                {"text": "Exam", "x0": 92, "x1": 115, "top": 40},
                {"text": "YES", "x0": 176, "x1": 192, "top": 40},
                {"text": "Other", "x0": 284, "x1": 305, "top": 40},
                {"text": "-", "x0": 307, "x1": 312, "top": 40},
                {"text": "See", "x0": 314, "x1": 328, "top": 40},
                {"text": "plan", "x0": 330, "x1": 348, "top": 40},
                {"text": "notes", "x0": 284, "x1": 305, "top": 49},
                {"text": "Custom", "x0": 20, "x1": 50, "top": 70},
                {"text": "Benefit", "x0": 52, "x1": 85, "top": 70},
                {"text": "YES", "x0": 176, "x1": 192, "top": 70},
                {"text": "Other", "x0": 284, "x1": 305, "top": 70},
                {"text": "-", "x0": 307, "x1": 312, "top": 70},
                {"text": "See", "x0": 314, "x1": 328, "top": 70},
                {"text": "plan", "x0": 330, "x1": 348, "top": 70},
                {"text": "notes", "x0": 284, "x1": 305, "top": 79},
                {"text": "Diagnostic", "x0": 20, "x1": 57, "top": 100},
                {"text": "YES", "x0": 176, "x1": 192, "top": 100},
                {"text": "Twice", "x0": 284, "x1": 305, "top": 100},
                {"text": "per", "x0": 307, "x1": 318, "top": 100},
                {"text": "Benefit", "x0": 320, "x1": 350, "top": 100},
            ]
        ]
        fields = imagen_row_form.plan_note_form_fields(pages)
        self.assertEqual(
            [item["category"] for item in fields],
            [
                "Diagnostic: Limited Exam",
                "D7953 Bone Graft",
                "D7953 Bone Graft Percentage",
            ],
        )
        self.assertEqual(fields[0]["field"], "limited_exams_limitations")
        form = {
            "plan_note_manifest": (
                '[{"field":"limited_exams_limitations","category":"Diagnostic: Limited Exam"}]'
            ),
            "limited_exams_limitations": "exam shares with D0150",
        }
        values = imagen_row_form.apply_plan_notes_from_form({}, form)
        self.assertEqual(
            values["limited_exams_limitations"], "exam shares with D0150"
        )
        self.assertEqual(values["_extra_plan_notes"], [])

    def test_sealants_percentage_uses_preventive_sealant_coverage(self):
        pages = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 353},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 353},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 353},
                {"text": "%Coverage", "x0": 236, "x1": 280, "top": 353},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 353},
                {"text": "Preventive", "x0": 20, "x1": 58, "top": 487},
                {"text": "YES", "x0": 176, "x1": 192, "top": 487},
                {"text": "100", "x0": 264, "x1": 278, "top": 487},
                {"text": "Preventive:", "x0": 20, "x1": 60, "top": 509},
                {"text": "Sealant", "x0": 62, "x1": 95, "top": 509},
                {"text": "YES", "x0": 176, "x1": 192, "top": 509},
                {"text": "0", "x0": 273, "x1": 280, "top": 509},
            ]
        ]
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                pages, "Preventive: Sealant"
            ),
            "0",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(pages, "Preventive"),
            "100",
        )
        frequency_pages = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 353},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 353},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 353},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 353},
                {"text": "Age", "x0": 375, "x1": 390, "top": 353},
                {"text": "Preventive:", "x0": 20, "x1": 60, "top": 509},
                {"text": "Sealant", "x0": 62, "x1": 95, "top": 509},
                {"text": "YES", "x0": 176, "x1": 192, "top": 509},
                {"text": "Once", "x0": 284, "x1": 305, "top": 509},
                {"text": "per", "x0": 307, "x1": 320, "top": 509},
                {"text": "Lifetime", "x0": 322, "x1": 360, "top": 509},
            ]
        ]
        self.assertEqual(
            imagen_row_form._limitation_text_for_form(
                imagen_row_form._frequency_limitation_for_category(
                    frequency_pages, "Preventive: Sealant"
                )
            ),
            "Once per Lifetime",
        )
        self.assertEqual(
            imagen_row_form._limitation_text_for_form("Other - See plan notes"),
            "",
        )

    def test_posterior_composite_limitations_use_restorative_frequency(self):
        pages = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 353},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 353},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 353},
                {"text": "%Coverage", "x0": 236, "x1": 280, "top": 353},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 353},
                {"text": "Age", "x0": 375, "x1": 390, "top": 353},
                {"text": "Restorative", "x0": 20, "x1": 61, "top": 553},
                {"text": "NO", "x0": 176, "x1": 188, "top": 553},
                {"text": "85", "x0": 268, "x1": 278, "top": 553},
                {"text": "Once", "x0": 284, "x1": 305, "top": 553},
                {"text": "per", "x0": 307, "x1": 320, "top": 553},
                {"text": "Two", "x0": 322, "x1": 340, "top": 553},
                {"text": "Benefit", "x0": 342, "x1": 370, "top": 553},
                {"text": "Years", "x0": 284, "x1": 310, "top": 562},
                {"text": "Restorative:", "x0": 20, "x1": 63, "top": 597},
                {"text": "Crowns", "x0": 66, "x1": 95, "top": 597},
                {"text": "NO", "x0": 176, "x1": 188, "top": 597},
                {"text": "70", "x0": 268, "x1": 278, "top": 597},
                {"text": "Other", "x0": 284, "x1": 305, "top": 597},
                {"text": "-", "x0": 306, "x1": 310, "top": 597},
                {"text": "See", "x0": 311, "x1": 324, "top": 597},
                {"text": "plan", "x0": 327, "x1": 345, "top": 597},
                {"text": "notes", "x0": 284, "x1": 305, "top": 606},
            ]
        ]
        self.assertEqual(
            imagen_row_form._limitation_text_for_form(
                imagen_row_form._frequency_limitation_for_category(
                    pages, "Restorative"
                )
            ),
            "Once per Two Benefit Years",
        )
        see_notes = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 10},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 10},
                {"text": "%Coverage", "x0": 236, "x1": 280, "top": 10},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 10},
                {"text": "Restorative", "x0": 20, "x1": 61, "top": 40},
                {"text": "NO", "x0": 176, "x1": 188, "top": 40},
                {"text": "85", "x0": 268, "x1": 278, "top": 40},
                {"text": "Other", "x0": 284, "x1": 305, "top": 40},
                {"text": "-", "x0": 307, "x1": 312, "top": 40},
                {"text": "See", "x0": 314, "x1": 328, "top": 40},
                {"text": "plan", "x0": 330, "x1": 348, "top": 40},
                {"text": "notes", "x0": 350, "x1": 370, "top": 40},
                {"text": "Restorative:", "x0": 20, "x1": 63, "top": 60},
                {"text": "Crowns", "x0": 66, "x1": 95, "top": 60},
                {"text": "NO", "x0": 176, "x1": 188, "top": 60},
                {"text": "70", "x0": 268, "x1": 278, "top": 60},
                {"text": "Once", "x0": 284, "x1": 305, "top": 60},
                {"text": "per", "x0": 307, "x1": 320, "top": 60},
                {"text": "Year", "x0": 322, "x1": 345, "top": 60},
            ]
        ]
        fields = imagen_row_form.plan_note_form_fields(see_notes)
        self.assertEqual(
            [item["field"] for item in fields],
            [
                "posterior_composite_d2391_limitations",
                "bone_graft_d7953_limitations",
                "bone_graft_d7953",
            ],
        )
        self.assertEqual(fields[0]["label"], "D2391 Posterior Composite Limitations")
        see_notes[0][7] = {"text": "0", "x0": 272, "x1": 280, "top": 40}
        self.assertEqual(
            [item["field"] for item in imagen_row_form.plan_note_form_fields(see_notes)],
            ["bone_graft_d7953_limitations", "bone_graft_d7953"],
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(pages, "Restorative"),
            "85",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                pages, "Restorative: Crowns"
            ),
            "70",
        )
        self.assertEqual(
            imagen_row_form._limitation_text_for_form(
                imagen_row_form._frequency_limitation_for_category(
                    pages, "Restorative: Crowns"
                )
            ),
            "",
        )
        crown_frequency = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 353},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 353},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 353},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 353},
                {"text": "Age", "x0": 375, "x1": 390, "top": 353},
                {"text": "Restorative:", "x0": 20, "x1": 63, "top": 597},
                {"text": "Crowns", "x0": 66, "x1": 95, "top": 597},
                {"text": "NO", "x0": 176, "x1": 188, "top": 597},
                {"text": "Once", "x0": 284, "x1": 305, "top": 597},
                {"text": "per", "x0": 307, "x1": 320, "top": 597},
                {"text": "5", "x0": 322, "x1": 330, "top": 597},
                {"text": "Years", "x0": 332, "x1": 355, "top": 597},
            ]
        ]
        self.assertEqual(
            imagen_row_form._limitation_text_for_form(
                imagen_row_form._frequency_limitation_for_category(
                    crown_frequency, "Restorative: Crowns"
                )
            ),
            "Once per 5 Years",
        )

    def test_buildup_limitations_use_restorative_buildups_frequency(self):
        pages = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 353},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 353},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 353},
                {"text": "%Coverage", "x0": 236, "x1": 280, "top": 353},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 353},
                {"text": "Age", "x0": 375, "x1": 390, "top": 353},
                {"text": "Restorative", "x0": 20, "x1": 61, "top": 553},
                {"text": "NO", "x0": 176, "x1": 188, "top": 553},
                {"text": "85", "x0": 268, "x1": 278, "top": 553},
                {"text": "Restorative:", "x0": 20, "x1": 63, "top": 620},
                {"text": "Buildups", "x0": 66, "x1": 100, "top": 620},
                {"text": "NO", "x0": 176, "x1": 188, "top": 620},
                {"text": "70", "x0": 268, "x1": 278, "top": 620},
                {"text": "Once", "x0": 284, "x1": 305, "top": 620},
                {"text": "per", "x0": 307, "x1": 320, "top": 620},
                {"text": "Tooth", "x0": 322, "x1": 345, "top": 620},
            ]
        ]
        self.assertEqual(
            imagen_row_form._limitation_text_for_form(
                imagen_row_form._frequency_limitation_for_category(
                    pages, "Restorative: Buildups"
                )
            ),
            "Once per Tooth",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                pages, "Restorative: Buildups"
            ),
            "70",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(pages, "Restorative"),
            "85",
        )
        self.assertEqual(
            imagen_row_form._limitation_text_for_form("Other - See plan notes"),
            "",
        )

    def test_endo_d3310_percentage_uses_endodontics_coverage(self):
        pages = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 10},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 10},
                {"text": "%Coverage", "x0": 236, "x1": 280, "top": 10},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 10},
                {"text": "Age", "x0": 375, "x1": 390, "top": 10},
                {"text": "Endodontics", "x0": 20, "x1": 64, "top": 641},
                {"text": "NO", "x0": 176, "x1": 188, "top": 641},
                {"text": "85", "x0": 268, "x1": 278, "top": 641},
                {"text": "Once", "x0": 284, "x1": 305, "top": 641},
                {"text": "per", "x0": 307, "x1": 320, "top": 641},
                {"text": "Lifetime", "x0": 322, "x1": 360, "top": 641},
                {"text": "Periodontics", "x0": 20, "x1": 64, "top": 659},
                {"text": "NO", "x0": 176, "x1": 188, "top": 659},
                {"text": "70", "x0": 268, "x1": 278, "top": 659},
            ]
        ]
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(pages, "Endodontics"),
            "85",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(pages, "Periodontics"),
            "70",
        )
        self.assertEqual(
            imagen_row_form._limitation_text_for_form(
                imagen_row_form._frequency_limitation_for_category(
                    pages, "Endodontics"
                )
            ),
            "Once per Lifetime",
        )
        see_notes = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 10},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 10},
                {"text": "%Coverage", "x0": 236, "x1": 280, "top": 10},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 10},
                {"text": "Endodontics", "x0": 20, "x1": 64, "top": 40},
                {"text": "NO", "x0": 176, "x1": 188, "top": 40},
                {"text": "85", "x0": 268, "x1": 278, "top": 40},
                {"text": "Other", "x0": 284, "x1": 305, "top": 40},
                {"text": "-", "x0": 307, "x1": 312, "top": 40},
                {"text": "See", "x0": 314, "x1": 328, "top": 40},
                {"text": "plan", "x0": 330, "x1": 348, "top": 40},
                {"text": "notes", "x0": 350, "x1": 370, "top": 40},
            ]
        ]
        fields = imagen_row_form.plan_note_form_fields(see_notes)
        self.assertEqual(
            [item["field"] for item in fields],
            [
                "endo_d3310_limitations",
                "bone_graft_d7953_limitations",
                "bone_graft_d7953",
            ],
        )
        self.assertEqual(fields[0]["label"], "Endo D3310 Limitations")
        see_notes[0][7] = {"text": "0", "x0": 272, "x1": 280, "top": 40}
        self.assertEqual(
            [item["field"] for item in imagen_row_form.plan_note_form_fields(see_notes)],
            ["bone_graft_d7953_limitations", "bone_graft_d7953"],
        )

    def test_perio_maintenance_limitations_use_category_frequency(self):
        pages = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 10},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 10},
                {"text": "%Coverage", "x0": 236, "x1": 280, "top": 10},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 10},
                {"text": "Age", "x0": 375, "x1": 390, "top": 10},
                {"text": "Periodontics", "x0": 20, "x1": 64, "top": 659},
                {"text": "NO", "x0": 176, "x1": 188, "top": 659},
                {"text": "70", "x0": 268, "x1": 278, "top": 659},
                {"text": "Once", "x0": 284, "x1": 305, "top": 659},
                {"text": "per", "x0": 307, "x1": 320, "top": 659},
                {"text": "Year", "x0": 322, "x1": 345, "top": 659},
                {"text": "Periodontics:", "x0": 20, "x1": 66, "top": 680},
                {"text": "Perio", "x0": 68, "x1": 90, "top": 680},
                {"text": "Maintenance", "x0": 92, "x1": 140, "top": 680},
                {"text": "NO", "x0": 176, "x1": 188, "top": 680},
                {"text": "100", "x0": 264, "x1": 278, "top": 680},
                {"text": "Twice", "x0": 284, "x1": 305, "top": 680},
                {"text": "per", "x0": 307, "x1": 320, "top": 680},
                {"text": "Year", "x0": 322, "x1": 345, "top": 680},
            ]
        ]
        self.assertEqual(
            imagen_row_form._limitation_text_for_form(
                imagen_row_form._frequency_limitation_for_category(
                    pages, "Periodontics: Perio Maintenance"
                )
            ),
            "Twice per Year",
        )
        self.assertEqual(
            imagen_row_form._limitation_text_for_form(
                imagen_row_form._frequency_limitation_for_category(
                    pages, "Periodontics"
                )
            ),
            "Once per Year",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                pages, "Periodontics: Perio Maintenance"
            ),
            "100",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(pages, "Periodontics"),
            "70",
        )

    def test_arestin_limitations_use_periodontics_arestin_frequency(self):
        pages = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 10},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 10},
                {"text": "%Coverage", "x0": 236, "x1": 280, "top": 10},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 10},
                {"text": "Age", "x0": 375, "x1": 390, "top": 10},
                {"text": "Periodontics", "x0": 20, "x1": 64, "top": 659},
                {"text": "NO", "x0": 176, "x1": 188, "top": 659},
                {"text": "70", "x0": 268, "x1": 278, "top": 659},
                {"text": "Once", "x0": 284, "x1": 305, "top": 659},
                {"text": "per", "x0": 307, "x1": 320, "top": 659},
                {"text": "Year", "x0": 322, "x1": 345, "top": 659},
                {"text": "Periodontics:", "x0": 20, "x1": 66, "top": 700},
                {"text": "Arestin", "x0": 68, "x1": 100, "top": 700},
                {"text": "NO", "x0": 176, "x1": 188, "top": 700},
                {"text": "85", "x0": 268, "x1": 278, "top": 700},
                {"text": "Once", "x0": 284, "x1": 305, "top": 700},
                {"text": "per", "x0": 307, "x1": 320, "top": 700},
                {"text": "Site", "x0": 322, "x1": 340, "top": 700},
            ]
        ]
        self.assertEqual(
            imagen_row_form._limitation_text_for_form(
                imagen_row_form._frequency_limitation_for_category(
                    pages, "Periodontics: Arestin"
                )
            ),
            "Once per Site",
        )
        self.assertEqual(
            imagen_row_form._limitation_text_for_form(
                imagen_row_form._frequency_limitation_for_category(
                    pages, "Periodontics"
                )
            ),
            "Once per Year",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                pages, "Periodontics: Arestin"
            ),
            "85",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(pages, "Periodontics"),
            "70",
        )

    def test_fmd_percentage_uses_periodontics_debridement_coverage(self):
        pages = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 10},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 10},
                {"text": "%Coverage", "x0": 236, "x1": 280, "top": 10},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 10},
                {"text": "Age", "x0": 375, "x1": 390, "top": 10},
                {"text": "Periodontics", "x0": 20, "x1": 64, "top": 659},
                {"text": "NO", "x0": 176, "x1": 188, "top": 659},
                {"text": "70", "x0": 268, "x1": 278, "top": 659},
                {"text": "Once", "x0": 284, "x1": 305, "top": 659},
                {"text": "per", "x0": 307, "x1": 320, "top": 659},
                {"text": "Year", "x0": 322, "x1": 345, "top": 659},
                {"text": "Periodontics:", "x0": 20, "x1": 66, "top": 720},
                {"text": "Debridement", "x0": 68, "x1": 120, "top": 720},
                {"text": "NO", "x0": 176, "x1": 188, "top": 720},
                {"text": "85", "x0": 268, "x1": 278, "top": 720},
                {"text": "Once", "x0": 284, "x1": 305, "top": 720},
                {"text": "per", "x0": 307, "x1": 320, "top": 720},
                {"text": "Lifetime", "x0": 322, "x1": 360, "top": 720},
            ]
        ]
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                pages, "Periodontics: Debridement"
            ),
            "85",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(pages, "Periodontics"),
            "70",
        )
        self.assertEqual(
            imagen_row_form._limitation_text_for_form(
                imagen_row_form._frequency_limitation_for_category(
                    pages, "Periodontics: Debridement"
                )
            ),
            "Once per Lifetime",
        )
        self.assertEqual(
            imagen_row_form._limitation_text_for_form(
                imagen_row_form._frequency_limitation_for_category(
                    pages, "Periodontics"
                )
            ),
            "Once per Year",
        )

    def test_denture_limitations_use_removable_prosth_frequency(self):
        pages = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 10},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 10},
                {"text": "%Coverage", "x0": 236, "x1": 280, "top": 10},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 10},
                {"text": "Age", "x0": 375, "x1": 390, "top": 10},
                {"text": "Prosth,", "x0": 20, "x1": 45, "top": 39},
                {"text": "Removable:", "x0": 48, "x1": 90, "top": 39},
                {"text": "Dentures/Partials", "x0": 92, "x1": 160, "top": 39},
                {"text": "NO", "x0": 176, "x1": 188, "top": 39},
                {"text": "70", "x0": 268, "x1": 278, "top": 39},
                {"text": "Once", "x0": 284, "x1": 305, "top": 39},
                {"text": "per", "x0": 307, "x1": 320, "top": 39},
                {"text": "Five", "x0": 322, "x1": 340, "top": 39},
                {"text": "Benefit", "x0": 342, "x1": 370, "top": 39},
                {"text": "Years", "x0": 284, "x1": 310, "top": 48},
                {"text": "Prosth,", "x0": 20, "x1": 45, "top": 61},
                {"text": "Fixed:", "x0": 48, "x1": 70, "top": 61},
                {"text": "Bridge", "x0": 72, "x1": 100, "top": 61},
                {"text": "NO", "x0": 176, "x1": 188, "top": 61},
                {"text": "50", "x0": 268, "x1": 278, "top": 61},
                {"text": "Twice", "x0": 284, "x1": 305, "top": 61},
                {"text": "per", "x0": 307, "x1": 320, "top": 61},
                {"text": "Year", "x0": 322, "x1": 345, "top": 61},
            ]
        ]
        self.assertEqual(
            imagen_row_form._limitation_text_for_form(
                imagen_row_form._frequency_limitation_for_category(
                    pages, "Prosth, Removable: Dentures/Partials"
                )
            ),
            "Once per Five Benefit Years",
        )
        self.assertEqual(
            imagen_row_form._limitation_text_for_form(
                imagen_row_form._frequency_limitation_for_category(
                    pages, "Prosth, Fixed: Bridge"
                )
            ),
            "Twice per Year",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                pages, "Prosth, Removable: Dentures/Partials"
            ),
            "70",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                pages, "Prosth, Fixed: Bridge"
            ),
            "50",
        )

    def test_implant_percentage_uses_implant_coverage(self):
        pages = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 10},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 10},
                {"text": "%Coverage", "x0": 236, "x1": 280, "top": 10},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 10},
                {"text": "Age", "x0": 375, "x1": 390, "top": 10},
                {"text": "Implant", "x0": 20, "x1": 50, "top": 80},
                {"text": "NO", "x0": 176, "x1": 188, "top": 80},
                {"text": "70", "x0": 268, "x1": 278, "top": 80},
                {"text": "Once", "x0": 284, "x1": 305, "top": 80},
                {"text": "per", "x0": 307, "x1": 320, "top": 80},
                {"text": "Seven", "x0": 322, "x1": 348, "top": 80},
                {"text": "Benefit", "x0": 350, "x1": 370, "top": 80},
                {"text": "Years", "x0": 284, "x1": 310, "top": 89},
                {"text": "Implant:", "x0": 20, "x1": 52, "top": 100},
                {"text": "Crown", "x0": 54, "x1": 80, "top": 100},
                {"text": "NO", "x0": 176, "x1": 188, "top": 100},
                {"text": "50", "x0": 268, "x1": 278, "top": 100},
                {"text": "Twice", "x0": 284, "x1": 305, "top": 100},
                {"text": "per", "x0": 307, "x1": 320, "top": 100},
                {"text": "Year", "x0": 322, "x1": 345, "top": 100},
            ]
        ]
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(pages, "Implant"),
            "70",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(pages, "Implant: Crown"),
            "50",
        )
        self.assertEqual(
            imagen_row_form._limitation_text_for_form(
                imagen_row_form._frequency_limitation_for_category(pages, "Implant")
            ),
            "Once per Seven Benefit Years",
        )
        self.assertEqual(
            imagen_row_form._limitation_text_for_form(
                imagen_row_form._frequency_limitation_for_category(
                    pages, "Implant: Crown"
                )
            ),
            "Twice per Year",
        )

    def test_abutment_limitations_use_implant_abutment_frequency(self):
        pages = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 10},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 10},
                {"text": "%Coverage", "x0": 236, "x1": 280, "top": 10},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 10},
                {"text": "Age", "x0": 375, "x1": 390, "top": 10},
                {"text": "Implant", "x0": 20, "x1": 50, "top": 80},
                {"text": "NO", "x0": 176, "x1": 188, "top": 80},
                {"text": "60", "x0": 268, "x1": 278, "top": 80},
                {"text": "Once", "x0": 284, "x1": 305, "top": 80},
                {"text": "per", "x0": 307, "x1": 320, "top": 80},
                {"text": "Seven", "x0": 322, "x1": 348, "top": 80},
                {"text": "Years", "x0": 350, "x1": 370, "top": 80},
                {"text": "Implant:", "x0": 20, "x1": 52, "top": 100},
                {"text": "Abutment", "x0": 54, "x1": 95, "top": 100},
                {"text": "NO", "x0": 176, "x1": 188, "top": 100},
                {"text": "70", "x0": 268, "x1": 278, "top": 100},
                {"text": "Once", "x0": 284, "x1": 305, "top": 100},
                {"text": "per", "x0": 307, "x1": 320, "top": 100},
                {"text": "Five", "x0": 322, "x1": 340, "top": 100},
                {"text": "Years", "x0": 342, "x1": 365, "top": 100},
            ]
        ]
        self.assertEqual(
            imagen_row_form._limitation_text_for_form(
                imagen_row_form._frequency_limitation_for_category(
                    pages, "Implant: Abutment"
                )
            ),
            "Once per Five Years",
        )
        self.assertEqual(
            imagen_row_form._limitation_text_for_form(
                imagen_row_form._frequency_limitation_for_category(pages, "Implant")
            ),
            "Once per Seven Years",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                pages, "Implant: Abutment"
            ),
            "70",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(pages, "Implant"),
            "60",
        )

    def test_simple_extraction_limitations_use_oral_surgery_simple_frequency(self):
        pages = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 10},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 10},
                {"text": "%Coverage", "x0": 236, "x1": 280, "top": 10},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 10},
                {"text": "Age", "x0": 375, "x1": 390, "top": 10},
                {"text": "Oral", "x0": 20, "x1": 38, "top": 120},
                {"text": "Surgery:", "x0": 40, "x1": 72, "top": 120},
                {"text": "Simple", "x0": 74, "x1": 100, "top": 120},
                {"text": "NO", "x0": 176, "x1": 188, "top": 120},
                {"text": "85", "x0": 268, "x1": 278, "top": 120},
                {"text": "Once", "x0": 284, "x1": 305, "top": 120},
                {"text": "per", "x0": 307, "x1": 320, "top": 120},
                {"text": "Lifetime", "x0": 322, "x1": 360, "top": 120},
                {"text": "Oral", "x0": 20, "x1": 38, "top": 140},
                {"text": "Surgery:", "x0": 40, "x1": 72, "top": 140},
                {"text": "Surgical", "x0": 74, "x1": 110, "top": 140},
                {"text": "NO", "x0": 176, "x1": 188, "top": 140},
                {"text": "70", "x0": 268, "x1": 278, "top": 140},
                {"text": "Twice", "x0": 284, "x1": 305, "top": 140},
                {"text": "per", "x0": 307, "x1": 320, "top": 140},
                {"text": "Year", "x0": 322, "x1": 345, "top": 140},
            ]
        ]
        self.assertEqual(
            imagen_row_form._limitation_text_for_form(
                imagen_row_form._frequency_limitation_for_category(
                    pages, "Oral Surgery: Simple"
                )
            ),
            "Once per Lifetime",
        )
        self.assertEqual(
            imagen_row_form._limitation_text_for_form(
                imagen_row_form._frequency_limitation_for_category(
                    pages, "Oral Surgery: Surgical"
                )
            ),
            "Twice per Year",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                pages, "Oral Surgery: Simple"
            ),
            "85",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                pages, "Oral Surgery: Surgical"
            ),
            "70",
        )

    def test_code_table_header_does_not_join_the_frequency_above_it(self):
        pages = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 10},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 10},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 10},
                {"text": "Age", "x0": 375, "x1": 390, "top": 10},
                {"text": "Oral", "x0": 20, "x1": 38, "top": 189},
                {"text": "Surgery:", "x0": 40, "x1": 72, "top": 189},
                {"text": "Surgical", "x0": 74, "x1": 110, "top": 189},
                {"text": "NO", "x0": 176, "x1": 188, "top": 189},
                {"text": "Once", "x0": 284, "x1": 305, "top": 189},
                {"text": "per", "x0": 307, "x1": 320, "top": 189},
                {"text": "Lifetime", "x0": 322, "x1": 360, "top": 189},
                {"text": "Code", "x0": 28, "x1": 44, "top": 208},
                {"text": "Ded.", "x0": 176, "x1": 190, "top": 208},
                {"text": "Waived", "x0": 192, "x1": 215, "top": 208},
                {"text": "Frequency", "x0": 284, "x1": 316, "top": 208},
                {"text": "Limitation", "x0": 318, "x1": 349, "top": 208},
                {"text": "Age", "x0": 369, "x1": 381, "top": 208},
                {"text": "Oral", "x0": 20, "x1": 38, "top": 238},
                {"text": "Surgery:", "x0": 40, "x1": 72, "top": 238},
                {"text": "Impacted", "x0": 74, "x1": 110, "top": 238},
                {"text": "NO", "x0": 176, "x1": 188, "top": 238},
                {"text": "NO", "x0": 284, "x1": 296, "top": 238},
                {"text": "LIMITATION", "x0": 298, "x1": 345, "top": 238},
            ]
        ]
        self.assertEqual(
            imagen_row_form._frequency_limitation_for_category(
                pages, "Oral Surgery: Surgical"
            ),
            "Once per Lifetime",
        )
        self.assertEqual(
            imagen_row_form._frequency_limitation_for_category(
                pages, "Oral Surgery: Impacted"
            ),
            "NO LIMITATION",
        )

    def test_bone_graft_frequency_includes_the_wrapped_line(self):
        pages = [
            [
                {"text": "Code", "x0": 28, "x1": 44, "top": 208},
                {"text": "Ded.", "x0": 176, "x1": 190, "top": 208},
                {"text": "Waived", "x0": 192, "x1": 215, "top": 208},
                {"text": "%Coverage", "x0": 244, "x1": 280, "top": 208},
                {"text": "Frequency", "x0": 284, "x1": 316, "top": 208},
                {"text": "Limitation", "x0": 318, "x1": 349, "top": 208},
                {"text": "Age", "x0": 369, "x1": 381, "top": 208},
                {"text": "*", "x0": 28, "x1": 32, "top": 220},
                {"text": "D7953", "x0": 32, "x1": 53, "top": 220},
                {"text": "-", "x0": 53, "x1": 57, "top": 220},
                {"text": "Bone", "x0": 57, "x1": 74, "top": 220},
                {"text": "Replacment", "x0": 74, "x1": 110, "top": 220},
                {"text": "Graft", "x0": 111, "x1": 127, "top": 220},
                {"text": "For", "x0": 127, "x1": 138, "top": 220},
                {"text": "Ridge", "x0": 139, "x1": 160, "top": 220},
                {"text": "NO", "x0": 176, "x1": 188, "top": 220},
                {"text": "70", "x0": 272, "x1": 282, "top": 220},
                {"text": "Once", "x0": 284, "x1": 305, "top": 220},
                {"text": "per", "x0": 301, "x1": 312, "top": 220},
                {"text": "84", "x0": 312, "x1": 321, "top": 220},
                {"text": "Month", "x0": 321, "x1": 341, "top": 220},
                {"text": "of", "x0": 341, "x1": 350, "top": 220},
                {"text": "Preserv", "x0": 28, "x1": 52, "top": 227},
                {"text": "-", "x0": 52, "x1": 56, "top": 227},
                {"text": "Per", "x0": 56, "x1": 68, "top": 227},
                {"text": "Site", "x0": 68, "x1": 84, "top": 227},
                {"text": "Date", "x0": 284, "x1": 299, "top": 227},
                {"text": "of", "x0": 299, "x1": 306, "top": 227},
                {"text": "Service", "x0": 306, "x1": 335, "top": 227},
                {"text": "Oral", "x0": 20, "x1": 38, "top": 238},
                {"text": "Surgery:", "x0": 40, "x1": 72, "top": 238},
                {"text": "Impacted", "x0": 74, "x1": 110, "top": 238},
                {"text": "NO", "x0": 176, "x1": 188, "top": 238},
                {"text": "NO", "x0": 284, "x1": 296, "top": 238},
                {"text": "LIMITATION", "x0": 298, "x1": 345, "top": 238},
            ]
        ]
        self.assertEqual(
            imagen_row_form._procedure_code_frequency(pages, "D7953"),
            "Once per 84 Month of Date of Service",
        )
        self.assertEqual(
            imagen_row_form._procedure_code_coverage(pages, "D7953"),
            "70",
        )
        blank = [
            [
                {"text": "Code", "x0": 28, "x1": 44, "top": 208},
                {"text": "Ded.", "x0": 176, "x1": 190, "top": 208},
                {"text": "Waived", "x0": 192, "x1": 215, "top": 208},
                {"text": "%Coverage", "x0": 244, "x1": 280, "top": 208},
                {"text": "Frequency", "x0": 284, "x1": 316, "top": 208},
                {"text": "Age", "x0": 369, "x1": 381, "top": 208},
                {"text": "*", "x0": 28, "x1": 32, "top": 220},
                {"text": "D7953", "x0": 32, "x1": 53, "top": 220},
                {"text": "Bone", "x0": 57, "x1": 74, "top": 220},
                {"text": "Graft", "x0": 111, "x1": 127, "top": 220},
                {"text": "NO", "x0": 176, "x1": 188, "top": 220},
            ]
        ]
        self.assertEqual(imagen_row_form._procedure_code_frequency(blank, "D7953"), "")
        self.assertEqual(imagen_row_form._procedure_code_coverage(blank, "D7953"), "")
        notes = imagen_row_form.plan_note_form_fields(blank)
        note_fields = [note["field"] for note in notes]
        self.assertIn("bone_graft_d7953_limitations", note_fields)
        self.assertIn("bone_graft_d7953", note_fields)
        filled_notes = imagen_row_form.plan_note_form_fields(pages)
        self.assertFalse(
            any(note["field"] == "bone_graft_d7953_limitations" for note in filled_notes)
        )
        self.assertFalse(
            any(note["field"] == "bone_graft_d7953" for note in filled_notes)
        )

    def test_bone_graft_limitations_come_from_d7953_note(self):
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 20, "top": top}

        notes = [
            word("Benefit", 20, 10),
            word("Plan", 55, 10),
            word("Notes", 80, 10),
            word("D7953:", 22, 40),
            word("Once", 70, 40),
            word("per", 100, 40),
            word("84", 120, 40),
            word("months", 140, 40),
            word("Missing", 22, 58),
            word("Tooth", 70, 58),
            word("Clause:", 100, 58),
            word("No", 150, 58),
        ]
        self.assertEqual(
            imagen_row_form._bone_graft_note([notes]),
            "Once per 84 months",
        )
        described = [
            word("Benefit", 20, 10),
            word("Plan", 55, 10),
            word("Notes", 80, 10),
            word("D7953", 22, 40),
            word("Bone", 60, 40),
            word("Graft:", 90, 40),
            word("1x", 130, 40),
            word("per", 150, 40),
            word("site", 170, 40),
        ]
        self.assertEqual(
            imagen_row_form._bone_graft_note([described]),
            "1x per site",
        )
        code_row = [
            word("Code", 28, 10),
            word("Ded.", 176, 10),
            word("Waived", 192, 10),
            word("%Coverage", 244, 10),
            word("Frequency", 284, 10),
            word("Age", 369, 10),
            word("D7953", 32, 40),
            word("NO", 176, 40),
            word("70", 272, 40),
            word("Other", 284, 40),
            word("-", 306, 40),
            word("See", 311, 40),
            word("plan", 327, 40),
            word("notes", 284, 49),
        ]
        pages = [code_row, notes]
        self.assertEqual(imagen_row_form._bone_graft_note(pages), "Once per 84 months")
        self.assertEqual(imagen_row_form._procedure_code_coverage(pages, "D7953"), "70")
        fields = imagen_row_form.plan_note_form_fields(pages)
        self.assertFalse(
            any(item["field"] == "bone_graft_d7953_limitations" for item in fields)
        )
        self.assertTrue(
            any(
                item["field"] == "bone_graft_d7953_limitations"
                for item in imagen_row_form.plan_note_form_fields([code_row])
            )
        )

    def test_bone_graft_note_spans_one_row_and_columns_stay_split(self):
        note_pdf = imagen_row_form.build_output_pdf_bytes(
            {
                "bone_graft_d7953": "63",
                "bone_graft_d7953_limitations": "Once per site from note",
                "bone_graft_d7953_source": "note",
            }
        )
        column_pdf = imagen_row_form.build_output_pdf_bytes(
            {
                "bone_graft_d7953": "63",
                "bone_graft_d7953_limitations": "Once per 84 Month",
                "bone_graft_d7953_source": "columns",
            }
        )
        note_text, _note_words, _note_pages = imagen_row_form._read_pdf_text_and_words(
            note_pdf
        )
        column_text, _column_words, _column_pages = (
            imagen_row_form._read_pdf_text_and_words(column_pdf)
        )
        note_slice = note_text[
            note_text.index("D7953 Bone Graft") : note_text.index("D9110 Palliative")
        ]
        column_slice = column_text[
            column_text.index("D7953 Bone Graft") : column_text.index("D9110 Palliative")
        ]
        self.assertIn("Once per site from note", note_slice)
        self.assertNotIn("63%", note_slice)
        self.assertIn("63%", column_slice)
        self.assertIn("Once per 84 Month", column_slice)

    def test_palliative_percentage_uses_exact_adjunct(self):
        pages = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 10},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 10},
                {"text": "%Coverage", "x0": 236, "x1": 280, "top": 10},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 10},
                {"text": "Adjunct", "x0": 20, "x1": 52, "top": 40},
                {"text": "NO", "x0": 176, "x1": 188, "top": 40},
                {"text": "0", "x0": 272, "x1": 280, "top": 40},
                {"text": "Other", "x0": 284, "x1": 305, "top": 40},
                {"text": "-", "x0": 307, "x1": 312, "top": 40},
                {"text": "See", "x0": 314, "x1": 328, "top": 40},
                {"text": "plan", "x0": 330, "x1": 348, "top": 40},
                {"text": "notes", "x0": 350, "x1": 370, "top": 40},
                {"text": "Adjunct:", "x0": 20, "x1": 50, "top": 60},
                {"text": "Sedation", "x0": 52, "x1": 90, "top": 60},
                {"text": "NO", "x0": 176, "x1": 188, "top": 60},
                {"text": "85", "x0": 268, "x1": 278, "top": 60},
                {"text": "Twice", "x0": 284, "x1": 305, "top": 60},
                {"text": "per", "x0": 307, "x1": 318, "top": 60},
                {"text": "Year", "x0": 320, "x1": 340, "top": 60},
                {"text": "Adjunct:", "x0": 20, "x1": 50, "top": 80},
                {"text": "Conscious", "x0": 52, "x1": 90, "top": 80},
                {"text": "Sedation", "x0": 92, "x1": 130, "top": 80},
                {"text": "NO", "x0": 176, "x1": 188, "top": 80},
                {"text": "70", "x0": 268, "x1": 278, "top": 80},
                {"text": "Once", "x0": 284, "x1": 305, "top": 80},
                {"text": "per", "x0": 307, "x1": 318, "top": 80},
                {"text": "Visit", "x0": 320, "x1": 345, "top": 80},
                {"text": "Adjunct:", "x0": 20, "x1": 50, "top": 100},
                {"text": "Nightguards", "x0": 52, "x1": 100, "top": 100},
                {"text": "NO", "x0": 176, "x1": 188, "top": 100},
                {"text": "60", "x0": 268, "x1": 278, "top": 100},
                {"text": "Once", "x0": 284, "x1": 305, "top": 100},
                {"text": "per", "x0": 307, "x1": 318, "top": 100},
                {"text": "Five", "x0": 320, "x1": 340, "top": 100},
                {"text": "Years", "x0": 342, "x1": 365, "top": 100},
            ]
        ]
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(pages, "Adjunct"),
            "0",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(pages, "Adjunct: Sedation"),
            "85",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                pages, "Adjunct: Conscious Sedation"
            ),
            "70",
        )
        self.assertEqual(
            imagen_row_form._frequency_limitation_for_category(
                pages, "Adjunct: Conscious Sedation"
            ),
            "Once per Visit",
        )
        self.assertEqual(
            imagen_row_form._limitation_text_for_form(
                imagen_row_form._frequency_limitation_for_category(
                    pages, "Adjunct: Conscious Sedation"
                )
            ),
            "Once per Visit",
        )
        self.assertEqual(
            imagen_row_form._frequency_limitation_for_category(
                pages, "Adjunct: Nightguards"
            ),
            "Once per Five Years",
        )
        self.assertEqual(
            imagen_row_form._limitation_text_for_form(
                imagen_row_form._frequency_limitation_for_category(
                    pages, "Adjunct: Nightguards"
                )
            ),
            "Once per Five Years",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                pages, "Adjunct: Nightguards"
            ),
            "60",
        )
        self.assertNotEqual(
            imagen_row_form._coverage_percent_for_category(pages, "Adjunct"),
            "85",
        )
        self.assertEqual(
            imagen_row_form._frequency_limitation_for_category(pages, "Adjunct"),
            "Other - See plan notes",
        )
        self.assertEqual(
            imagen_row_form._limitation_text_for_form(
                imagen_row_form._frequency_limitation_for_category(pages, "Adjunct")
            ),
            "",
        )
        self.assertEqual(
            imagen_row_form._frequency_limitation_for_category(
                pages, "Adjunct: Sedation"
            ),
            "Twice per Year",
        )
        self.assertEqual(
            imagen_row_form._limitation_text_for_form(
                imagen_row_form._frequency_limitation_for_category(
                    pages, "Adjunct: Sedation"
                )
            ),
            "Twice per Year",
        )
        notes = imagen_row_form.plan_note_form_fields(pages)
        self.assertFalse(
            any(note["field"] == "sedation_d9223_limitations" for note in notes)
        )
        self.assertFalse(
            any(note["field"] == "palliative_d9110_limitations" for note in notes)
        )
        sedation_notes = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 10},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 10},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 10},
                {"text": "Adjunct:", "x0": 20, "x1": 50, "top": 40},
                {"text": "Sedation", "x0": 52, "x1": 90, "top": 40},
                {"text": "NO", "x0": 176, "x1": 188, "top": 40},
                {"text": "Other", "x0": 284, "x1": 305, "top": 40},
                {"text": "-", "x0": 307, "x1": 312, "top": 40},
                {"text": "See", "x0": 314, "x1": 328, "top": 40},
                {"text": "plan", "x0": 330, "x1": 348, "top": 40},
                {"text": "notes", "x0": 350, "x1": 370, "top": 40},
            ]
        ]
        sedation = imagen_row_form.plan_note_form_fields(sedation_notes)[0]
        self.assertEqual(sedation["field"], "sedation_d9223_limitations")
        self.assertEqual(sedation["label"], "D9223 Sedation Limitations")
        nitrous_notes = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 10},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 10},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 10},
                {"text": "Adjunct:", "x0": 20, "x1": 50, "top": 40},
                {"text": "Conscious", "x0": 52, "x1": 90, "top": 40},
                {"text": "Sedation", "x0": 92, "x1": 130, "top": 40},
                {"text": "NO", "x0": 176, "x1": 188, "top": 40},
                {"text": "Other", "x0": 284, "x1": 305, "top": 40},
                {"text": "-", "x0": 307, "x1": 312, "top": 40},
                {"text": "See", "x0": 314, "x1": 328, "top": 40},
                {"text": "plan", "x0": 330, "x1": 348, "top": 40},
                {"text": "notes", "x0": 350, "x1": 370, "top": 40},
            ]
        ]
        nitrous = imagen_row_form.plan_note_form_fields(nitrous_notes)[0]
        self.assertEqual(nitrous["field"], "nitrous_d9230_limitations")
        self.assertEqual(nitrous["label"], "D9230 Nitrous Limitations")
        nightguard_notes = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 10},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 10},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 10},
                {"text": "Adjunct:", "x0": 20, "x1": 50, "top": 40},
                {"text": "Nightguards", "x0": 52, "x1": 100, "top": 40},
                {"text": "NO", "x0": 176, "x1": 188, "top": 40},
                {"text": "Other", "x0": 284, "x1": 305, "top": 40},
                {"text": "-", "x0": 307, "x1": 312, "top": 40},
                {"text": "See", "x0": 314, "x1": 328, "top": 40},
                {"text": "plan", "x0": 330, "x1": 348, "top": 40},
                {"text": "notes", "x0": 350, "x1": 370, "top": 40},
            ]
        ]
        nightguard = imagen_row_form.plan_note_form_fields(nightguard_notes)[0]
        self.assertEqual(nightguard["field"], "nightguard_d9944_limitations")
        self.assertEqual(nightguard["label"], "D9944 Occlusal Guard Limitations")

    def test_orthodontics_percentage_uses_exact_category(self):
        pages = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 10},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 10},
                {"text": "%Coverage", "x0": 236, "x1": 280, "top": 10},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 10},
                {"text": "Orthodontics", "x0": 20, "x1": 70, "top": 40},
                {"text": "NO", "x0": 176, "x1": 188, "top": 40},
                {"text": "50", "x0": 268, "x1": 278, "top": 40},
                {"text": "Orthodontics:", "x0": 20, "x1": 70, "top": 60},
                {"text": "Child", "x0": 72, "x1": 95, "top": 60},
                {"text": "NO", "x0": 176, "x1": 188, "top": 60},
                {"text": "80", "x0": 268, "x1": 278, "top": 60},
            ]
        ]
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(pages, "Orthodontics"),
            "50",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                pages, "Orthodontics: Child"
            ),
            "80",
        )
        self.assertEqual(
            imagen_row_form._ortho_deductible_text(pages),
            "NO",
        )
        waived = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 10},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 10},
                {"text": "Orthodontics", "x0": 20, "x1": 70, "top": 40},
                {"text": "YES", "x0": 176, "x1": 192, "top": 40},
                {"text": "Orthodontics:", "x0": 20, "x1": 70, "top": 60},
                {"text": "Child", "x0": 72, "x1": 95, "top": 60},
                {"text": "NO", "x0": 176, "x1": 188, "top": 60},
            ]
        ]
        self.assertEqual(imagen_row_form._ortho_deductible_text(waived), "YES")
        see_notes = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 10},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 10},
                {"text": "Orthodontics", "x0": 20, "x1": 70, "top": 40},
                {"text": "Other", "x0": 284, "x1": 305, "top": 40},
                {"text": "-", "x0": 307, "x1": 312, "top": 40},
                {"text": "See", "x0": 314, "x1": 328, "top": 40},
                {"text": "plan", "x0": 330, "x1": 348, "top": 40},
                {"text": "notes", "x0": 350, "x1": 370, "top": 40},
            ]
        ]
        self.assertFalse(
            any(
                note["field"] == "orthodontics_notes"
                for note in imagen_row_form.plan_note_form_fields(see_notes)
            )
        )

    def test_not_covered_orthodontics_sets_the_other_ortho_details(self):
        filled, updates = imagen_row_form.fill_missing_fields(
            {
                "ortho_age_limits": "19",
                "ortho_lifetime_max": "1500",
                "ortho_ltm_remaining": "400",
                "ortho_deductible": "Deductible Apply",
            },
            {
                "orthodontics_coverage": "0",
                "ortho_age_limits": "19",
                "ortho_lifetime_max": "1500",
                "ortho_deductible": "Deductible Apply",
            },
        )
        for key in (
            "ortho_age_limits",
            "ortho_lifetime_max",
            "ortho_ltm_remaining",
            "ortho_deductible",
        ):
            self.assertEqual(filled[key], "Not Covered")
            self.assertEqual(updates[key], "Not Covered")
        covered, covered_updates = imagen_row_form.fill_missing_fields(
            {"ortho_age_limits": "19"},
            {"orthodontics_coverage": "50", "ortho_lifetime_max": "1500"},
        )
        self.assertEqual(covered["ortho_age_limits"], "19")
        self.assertEqual(covered["ortho_lifetime_max"], "1500")
        self.assertNotIn("ortho_age_limits", covered_updates)
        pdf_bytes = imagen_row_form.build_output_pdf_bytes(
            {
                "orthodontics_coverage": "0",
                "ortho_age_limits": "19",
                "ortho_lifetime_max": "1500",
                "ortho_ltm_remaining": "400",
                "ortho_deductible": "Deductible Apply",
            }
        )
        text = imagen_row_form.extract_text_from_pdf_bytes(pdf_bytes)
        self.assertIn("Not Covered", text)
        self.assertNotIn("1500", text)
        self.assertNotIn("400", text)
        self.assertNotIn("Deductible Apply", text)

    def test_date_verified_uses_the_same_date_validation(self):
        self.assertEqual(imagen_row_form._format_mmddyyyy("3/4/2026"), "03/04/2026")
        self.assertEqual(imagen_row_form._format_mmddyyyy("02/31/2026"), "")
        values = imagen_row_form.values_from_form(
            {
                "date_verified": "3/4/2026",
                "effective_date_of_plan": "02/31/2026",
            }
        )
        self.assertEqual(values["date_verified"], "03/04/2026")
        self.assertEqual(values["effective_date_of_plan"], "")

    def test_deductible_applies_to_comes_from_benefit_plan_notes(self):
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 8 * len(text), "top": top}

        pages = [
            [
                word("Benefit", 20, 10),
                word("Plan", 70, 10),
                word("Notes", 100, 10),
                word("Deductible", 20, 30),
                word("Applies", 80, 30),
                word("to:", 130, 30),
                word("Basic,", 160, 30),
                word("Major", 210, 30),
                word("and", 20, 42),
                word("Ortho", 50, 42),
                word("Missing", 20, 60),
                word("Tooth", 70, 60),
                word("Clause:", 110, 60),
                word("No", 160, 60),
            ]
        ]
        self.assertEqual(
            imagen_row_form._deductible_applies_note(pages),
            "Basic, Major and Ortho",
        )
        self.assertEqual(
            imagen_row_form._deductible_applies_note(
                [
                    [
                        word("Category", 20, 10),
                        word("Waived", 176, 10),
                        word("Restorative", 20, 30),
                        word("NO", 176, 30),
                    ]
                ]
            ),
            "",
        )

    def test_annual_max_preventative_comes_from_benefit_plan_notes(self):
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 8 * len(text), "top": top}

        pages = [
            [
                word("Benefit", 20, 10),
                word("Plan", 70, 10),
                word("Notes", 100, 10),
                word("Does", 20, 30),
                word("Max", 55, 30),
                word("Apply", 85, 30),
                word("to", 120, 30),
                word("Preventative:", 145, 30),
                word("Yes", 240, 30),
                word("FMX/Pano", 20, 48),
                word("Shared", 70, 48),
                word("freq?", 110, 48),
                word("Yes/No", 150, 48),
                word(":", 190, 48),
                word("Yes", 200, 48),
            ]
        ]
        self.assertEqual(
            imagen_row_form._max_applies_preventative_note(pages),
            "Yes",
        )

    def test_waiting_periods_come_from_benefit_plan_notes(self):
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 8 * len(text), "top": top}

        pages = [
            [
                word("Benefit", 20, 10),
                word("Plan", 70, 10),
                word("Notes", 100, 10),
                word("Waiting", 20, 30),
                word("Period", 70, 30),
                word("Applies:", 115, 30),
                word("Yes", 175, 30),
                word("-Prosthodontics", 205, 30),
                word("and", 310, 30),
                word("Implants", 340, 30),
                word("12", 400, 30),
                word("months", 420, 30),
                word("Sealants", 20, 48),
                word("(D1351)", 70, 48),
                word("Perm", 120, 48),
                word("Molars", 155, 48),
                word("only?", 200, 48),
                word(":", 240, 48),
                word("Child", 250, 48),
            ]
        ]
        self.assertEqual(
            imagen_row_form._waiting_period_applies_note(pages),
            "Yes -Prosthodontics and Implants 12 months",
        )

    def test_perm_molars_come_from_sealants_benefit_plan_note(self):
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 8 * len(text), "top": top}

        pages = [
            [
                word("Benefit", 20, 10),
                word("Plan", 70, 10),
                word("Notes", 100, 10),
                word("Sealants", 20, 30),
                word("(D1351)", 80, 30),
                word("Perm", 140, 30),
                word("Molars", 175, 30),
                word("only?", 220, 30),
                word(":", 260, 30),
                word("Child", 275, 30),
                word("up", 320, 30),
                word("to", 345, 30),
                word("age", 370, 30),
                word("9", 400, 30),
                word("D9110", 20, 48),
                word(":", 70, 48),
                word("3x6", 85, 48),
                word("months.", 115, 48),
            ]
        ]
        self.assertEqual(
            imagen_row_form._perm_molars_note(pages),
            "Child up to age 9",
        )

    def test_fillings_downgrade_comes_from_benefit_plan_notes(self):
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 8 * len(text), "top": top}

        pages = [
            [
                word("Benefit", 20, 10),
                word("Plan", 70, 10),
                word("Notes", 100, 10),
                word("Fillings", 20, 30),
                word("Downgrade(D2391):", 80, 30),
                word("No", 220, 30),
                word("Crowns", 20, 48),
                word("Downgrade:-", 70, 48),
                word("No", 160, 48),
            ]
        ]
        self.assertEqual(
            imagen_row_form._fillings_downgrade_note(pages),
            "No",
        )

    def test_quads_one_day_comes_from_srp_benefit_plan_note(self):
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 8 * len(text), "top": top}

        pages = [
            [
                word("Benefit", 20, 10),
                word("Plan", 70, 10),
                word("Notes", 100, 10),
                word("SRP", 20, 30),
                word("(D4341/D4342)", 50, 30),
                word("How", 150, 30),
                word("many", 180, 30),
                word("quads", 220, 30),
                word("allowed", 260, 30),
                word("in", 320, 30),
                word("one", 340, 30),
                word("day?", 370, 30),
                word("2", 410, 30),
                word("D4910", 20, 48),
                word("combined", 70, 48),
                word("with", 130, 48),
                word("D1110?", 160, 48),
                word("Yes", 210, 48),
            ]
        ]
        self.assertEqual(imagen_row_form._quads_one_day_note(pages), "2")

    def test_d4910_combined_comes_from_benefit_plan_notes(self):
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 8 * len(text), "top": top}

        pages = [
            [
                word("Benefit", 20, 10),
                word("Plan", 70, 10),
                word("Notes", 100, 10),
                word("D4910", 20, 30),
                word("combined", 70, 30),
                word("with", 130, 30),
                word("D1110?", 165, 30),
                word("Yes", 220, 30),
                word("(Gingival", 20, 48),
                word("Inflammation)", 90, 48),
                word("D4346", 190, 48),
                word("combined", 240, 48),
                word("with", 300, 48),
                word("D1110?", 335, 48),
                word("Yes", 390, 48),
            ]
        ]
        self.assertEqual(imagen_row_form._d4910_combined_note(pages), "Yes")

    def test_prep_or_seat_comes_from_benefit_plan_notes(self):
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 8 * len(text), "top": top}

        pages = [
            [
                word("Benefit", 20, 10),
                word("Plan", 70, 10),
                word("Notes", 100, 10),
                word("Paid", 20, 30),
                word("on", 55, 30),
                word("Prep", 75, 30),
                word("or", 110, 30),
                word("Seat", 130, 30),
                word("Date?", 165, 30),
                word("Seat", 210, 30),
                word("Date", 245, 30),
                word("Missing", 20, 48),
                word("Tooth", 80, 48),
                word("Clause:", 120, 48),
                word("No", 175, 48),
            ]
        ]
        self.assertEqual(
            imagen_row_form._prep_or_seat_note(pages),
            "Seat Date",
        )

    def test_fluoride_plan_note_fills_the_limitation_without_a_text_field(self):
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 20, "top": top}

        coverage = [
            word("Category", 20, 10),
            word("Ded.", 176, 10),
            word("Waived", 196, 10),
            word("Frequency", 284, 10),
            word("Preventive:", 20, 40),
            word("Fluoride", 62, 40),
            word("YES", 176, 40),
            word("Other", 284, 40),
            word("-", 306, 40),
            word("See", 311, 40),
            word("plan", 327, 40),
            word("notes", 284, 49),
            word("Preventive:", 20, 70),
            word("Sealant", 62, 70),
            word("YES", 176, 70),
            word("Other", 284, 70),
            word("-", 306, 70),
            word("See", 311, 70),
            word("plan", 327, 70),
            word("notes", 284, 79),
        ]
        notes = [
            word("Benefit", 20, 10),
            word("Plan", 55, 10),
            word("Notes", 80, 10),
            word("Fluoride(D1206):", 22, 40),
            word("NCB", 90, 40),
            word("Sealants", 22, 58),
            word("(D1351):", 70, 58),
            word("NCB", 110, 58),
        ]
        pages = [coverage, notes]
        self.assertEqual(imagen_row_form._fluoride_benefit_plan_note(pages), "NCB")
        self.assertEqual(imagen_row_form._sealants_benefit_plan_note(pages), "NCB")
        fields = imagen_row_form.plan_note_form_fields(pages)
        self.assertFalse(
            any(item["field"] == "fluoride_d1206_limitations" for item in fields)
        )
        self.assertFalse(
            any(item["field"] == "sealants_limitations" for item in fields)
        )
        wrapped = [
            word("Benefit", 20, 10),
            word("Plan", 55, 10),
            word("Notes", 80, 10),
            word("Fluoride", 22, 40),
            word("(D1206):", 70, 40),
            word("Twice", 120, 40),
            word("per", 150, 40),
            word("calendar", 22, 52),
            word("year", 70, 52),
            word("Sealants", 22, 70),
            word("(D1351):", 70, 70),
            word("NCB", 120, 70),
        ]
        self.assertEqual(
            imagen_row_form._fluoride_benefit_plan_note([coverage, wrapped]),
            "Twice per calendar year",
        )
        missing_notes = imagen_row_form.plan_note_form_fields([coverage])
        self.assertTrue(
            any(item["field"] == "fluoride_d1206_limitations" for item in missing_notes)
        )
        self.assertTrue(
            any(item["field"] == "sealants_limitations" for item in missing_notes)
        )

    def test_nightguard_plan_note_fills_the_limitation_without_a_text_field(self):
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 20, "top": top}

        coverage = [
            word("Category", 20, 10),
            word("Ded.", 176, 10),
            word("Waived", 196, 10),
            word("Frequency", 284, 10),
            word("Adjunct:", 20, 40),
            word("Nightguards", 62, 40),
            word("NO", 176, 40),
            word("Other", 284, 40),
            word("-", 306, 40),
            word("See", 311, 40),
            word("plan", 327, 40),
            word("notes", 284, 49),
        ]
        notes = [
            word("Benefit", 20, 10),
            word("Plan", 55, 10),
            word("Notes", 80, 10),
            word("Night/Occlusal", 22, 40),
            word("Guard", 90, 40),
            word("(D9944/D9945):", 120, 40),
            word("1x", 190, 40),
            word("per", 210, 40),
            word("3", 230, 40),
            word("cal", 245, 40),
            word("years", 265, 40),
            word("Ortho", 22, 58),
            word("Coverage", 55, 58),
        ]
        pages = [coverage, notes]
        self.assertEqual(
            imagen_row_form._nightguard_benefit_plan_note(pages),
            "1x per 3 cal years",
        )
        fields = imagen_row_form.plan_note_form_fields(pages)
        self.assertFalse(
            any(item["field"] == "nightguard_d9944_limitations" for item in fields)
        )
        self.assertTrue(
            any(
                item["field"] == "nightguard_d9944_limitations"
                for item in imagen_row_form.plan_note_form_fields([coverage])
            )
        )

    def test_nitrous_plan_note_fills_the_limitation_without_a_text_field(self):
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 20, "top": top}

        coverage = [
            word("Category", 20, 10),
            word("Ded.", 176, 10),
            word("Waived", 196, 10),
            word("Frequency", 284, 10),
            word("Adjunct:", 20, 40),
            word("Conscious", 62, 40),
            word("Sedation", 100, 40),
            word("NO", 176, 40),
            word("Other", 284, 40),
            word("-", 306, 40),
            word("See", 311, 40),
            word("plan", 327, 40),
            word("notes", 284, 49),
        ]
        notes = [
            word("Benefit", 20, 10),
            word("Plan", 55, 10),
            word("Notes", 80, 10),
            word("Nitrous", 22, 40),
            word("(D9230):", 70, 40),
            word("NCB", 120, 40),
            word("Night/Occlusal", 22, 58),
            word("Guard", 90, 58),
            word("(D9944/D9945):", 120, 58),
            word("1x", 190, 58),
        ]
        pages = [coverage, notes]
        self.assertEqual(imagen_row_form._nitrous_benefit_plan_note(pages), "NCB")
        fields = imagen_row_form.plan_note_form_fields(pages)
        self.assertFalse(
            any(item["field"] == "nitrous_d9230_limitations" for item in fields)
        )
        self.assertTrue(
            any(
                item["field"] == "nitrous_d9230_limitations"
                for item in imagen_row_form.plan_note_form_fields([coverage])
            )
        )

    def test_perio_maint_plan_note_fills_the_limitation_without_a_text_field(self):
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 20, "top": top}

        coverage = [
            word("Category", 20, 10),
            word("Ded.", 176, 10),
            word("Waived", 196, 10),
            word("Frequency", 284, 10),
            word("Periodontics:", 20, 40),
            word("Perio", 80, 40),
            word("Maintenance", 110, 40),
            word("NO", 176, 40),
            word("Other", 284, 40),
            word("-", 306, 40),
            word("See", 311, 40),
            word("plan", 327, 40),
            word("notes", 284, 49),
        ]
        notes = [
            word("Benefit", 20, 10),
            word("Plan", 55, 10),
            word("Notes", 80, 10),
            word("Perio", 22, 40),
            word("Maintenance", 50, 40),
            word("(D4910):", 110, 40),
            word("4x", 160, 40),
            word("per", 180, 40),
            word("cal", 200, 40),
            word("year,", 220, 40),
            word("in", 250, 40),
            word("combination", 270, 40),
            word("with", 320, 40),
            word("routine", 350, 40),
            word("cleanings", 390, 40),
            word("Arestin", 22, 58),
            word("(D4381):", 70, 58),
            word("3x", 120, 58),
        ]
        pages = [coverage, notes]
        self.assertEqual(
            imagen_row_form._perio_maint_benefit_plan_note(pages),
            "4x per cal year, in combination with routine cleanings",
        )
        fields = imagen_row_form.plan_note_form_fields(pages)
        self.assertFalse(
            any(item["field"] == "perio_maint_limitations" for item in fields)
        )
        self.assertTrue(
            any(
                item["field"] == "perio_maint_limitations"
                for item in imagen_row_form.plan_note_form_fields([coverage])
            )
        )

    def test_arestin_plan_note_fills_the_limitation_without_a_text_field(self):
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 20, "top": top}

        coverage = [
            word("Category", 20, 10),
            word("Ded.", 176, 10),
            word("Waived", 196, 10),
            word("Frequency", 284, 10),
            word("Periodontics:", 20, 40),
            word("Arestin", 80, 40),
            word("NO", 176, 40),
            word("Other", 284, 40),
            word("-", 306, 40),
            word("See", 311, 40),
            word("plan", 327, 40),
            word("notes", 284, 49),
        ]
        notes = [
            word("Benefit", 20, 10),
            word("Plan", 55, 10),
            word("Notes", 80, 10),
            word("Arestin", 22, 40),
            word("(D4381):", 70, 40),
            word("3x", 120, 40),
            word("per", 140, 40),
            word("1", 160, 40),
            word("cal", 175, 40),
            word("year", 195, 40),
            word("Nitrous", 22, 58),
            word("(D9230):", 70, 58),
            word("NCB", 120, 58),
        ]
        pages = [coverage, notes]
        self.assertEqual(
            imagen_row_form._arestin_benefit_plan_note(pages),
            "3x per 1 cal year",
        )
        fields = imagen_row_form.plan_note_form_fields(pages)
        self.assertFalse(
            any(item["field"] == "arestin_d4381_limitations" for item in fields)
        )
        self.assertTrue(
            any(
                item["field"] == "arestin_d4381_limitations"
                for item in imagen_row_form.plan_note_form_fields([coverage])
            )
        )

    def test_limited_exams_plan_note_fills_the_limitation_without_a_text_field(self):
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 20, "top": top}

        coverage = [
            word("Category", 20, 10),
            word("Ded.", 176, 10),
            word("Waived", 196, 10),
            word("Frequency", 284, 10),
            word("Diagnostic:", 20, 40),
            word("Limited", 80, 40),
            word("Exam", 120, 40),
            word("YES", 176, 40),
            word("Other", 284, 40),
            word("-", 306, 40),
            word("See", 311, 40),
            word("plan", 327, 40),
            word("notes", 284, 49),
        ]
        notes = [
            word("Benefit", 20, 10),
            word("Plan", 55, 10),
            word("Notes", 80, 10),
            word("Exams", 22, 40),
            word("(D0120/D0140/D0150):", 60, 40),
            word("2x", 160, 40),
            word("per", 180, 40),
            word("cal", 200, 40),
            word("year", 220, 40),
            word("Do", 250, 40),
            word("exams", 270, 40),
            word("share", 300, 40),
            word("freq:", 340, 40),
            word("Yes", 370, 40),
            word("Bitewings", 22, 58),
            word("(D0274):", 80, 58),
            word("1x", 130, 58),
        ]
        pages = [coverage, notes]
        self.assertEqual(
            imagen_row_form._exams_benefit_plan_note(pages),
            "2x per cal year Do exams share freq: Yes",
        )
        fields = imagen_row_form.plan_note_form_fields(pages)
        self.assertFalse(
            any(item["field"] == "limited_exams_limitations" for item in fields)
        )
        self.assertTrue(
            any(
                item["field"] == "limited_exams_limitations"
                for item in imagen_row_form.plan_note_form_fields([coverage])
            )
        )

    def test_upload_pdf_name_must_match_the_link(self):
        self.assertEqual(
            imagen_row_form.upload_pdf_name_error(
                "Dobis, William - UCCI.pdf",
                "Dobis, William",
                "UCCI",
            ),
            "",
        )
        self.assertEqual(
            imagen_row_form.upload_pdf_name_error(
                "dobis, william - ucci.PDF",
                " Dobis,  William ",
                "UCCI",
            ),
            "",
        )
        for filename in (
            "Dobis, William- Denticon.pdf",
            "Dobis, William -Denticon.pdf",
            "Dobis, William-Denticon.pdf",
        ):
            self.assertEqual(
                imagen_row_form.upload_pdf_name_error(
                    filename,
                    "Dobis, William",
                    "Denticon",
                ),
                "",
                filename,
            )
        self.assertEqual(
            imagen_row_form.upload_pdf_name_error(
                "Mary-Jane Doe-Aetna.pdf",
                "Mary-Jane Doe",
                "Aetna",
            ),
            "",
        )
        for filename in (
            "Joslin, Cendy - Paramount Dental/HRI.pdf",
            "Joslin, Cendy - Paramount Dental:HRI.pdf",
            "Joslin, Cendy - Paramount DentalHRI.pdf",
            "Joslin, Cendy Paramount Paramount Dental:HRI.pdf",
        ):
            self.assertEqual(
                imagen_row_form.upload_pdf_name_error(
                    filename,
                    "Joslin, Cendy",
                    "Paramount Dental/HRI",
                ),
                "",
                filename,
            )
        self.assertIn(
            "Paramount Dental/HRI.pdf",
            imagen_row_form.upload_pdf_name_error(
                "Joslin, Cendy - UHC.pdf",
                "Joslin, Cendy",
                "Paramount Dental/HRI",
            ),
        )
        self.assertIn(
            "Paramount Dental/HRI.pdf",
            imagen_row_form.upload_pdf_name_error(
                "Joslin, Cendyfoo - Paramount DentalHRI.pdf",
                "Joslin, Cendy",
                "Paramount Dental/HRI",
            ),
        )
        mismatch = imagen_row_form.upload_pdf_name_error(
            "Other, Patient - UCCI.pdf",
            "Dobis, William",
            "UCCI",
        )
        self.assertIn("Dobis, William - UCCI.pdf", mismatch)
        self.assertIn(
            "Patient Name and (PMS) Payer",
            imagen_row_form.upload_pdf_name_error("Dobis, William - UCCI.pdf", "", "UCCI"),
        )
        self.assertEqual(
            imagen_row_form.upload_pdf_name_error("Any Plan.pdf", "", ""),
            "",
        )
        self.assertEqual(
            imagen_row_form.output_pdf_download_name(
                {
                    "patient_name": "Joslin, Cendy",
                    "pms_payer": "Paramount Dental/HRI",
                    "pms_patient_id": "67890",
                },
                "bv",
            ),
            "Joslin, Cendy-Paramount DentalHRI-67890-BV.pdf",
        )
        self.assertEqual(
            imagen_row_form.output_pdf_download_name(
                {
                    "patient_name": "Joslin, Cendy",
                    "pms_payer": "Paramount Dental/HRI",
                    "pms_patient_id": "67890",
                },
                "ev",
            ),
            "Joslin, Cendy-Paramount DentalHRI-67890-EV.pdf",
        )
        self.assertEqual(
            imagen_row_form.output_pdf_download_name(
                {
                    "patient_name": "Jane Doe",
                    "pms_payer": "Aetna",
                    "pms_patient_id": "AB-12345",
                },
                "bv",
            ),
            "Jane Doe-Aetna-AB12345-BV.pdf",
        )

    def test_missing_required_fields(self):
        missing = imagen_row_form.missing_required_fields({"patient_name": "Jane"})
        self.assertIn("Patient DOB", missing)
        self.assertNotIn("Patient Name", missing)

    def test_has_form_query(self):
        self.assertTrue(imagen_row_form.has_form_query({"patient_name": "Jane"}))
        self.assertFalse(imagen_row_form.has_form_query({"other": "x"}))


    def test_two_line_coverage_header_keeps_percent_and_frequency(self):
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 20, "top": top}

        pages = [[
            word("Category", 20, 10),
            word("Pre-Auth", 153, 10),
            word("Ded.", 211, 10),
            word("%Coverage", 267, 10),
            word("Frequency", 314, 10),
            word("Age", 391, 10),
            word("Age", 456, 10),
            word("Waiting", 535, 10),
            word("Required", 153, 22),
            word("Waived", 211, 22),
            word("Limitation", 314, 22),
            word("Diagnostic", 20, 40),
            word("NO", 153, 40),
            word("YES", 211, 40),
            word("100", 295, 40),
            word("Once", 314, 40),
            word("every", 336, 40),
            word("6", 357, 40),
            word("month", 314, 52),
            word("of", 339, 52),
            word("Date", 348, 52),
            word("of", 367, 52),
            word("Service", 314, 64),
            word("Prosth,", 20, 80),
            word("Removable:", 47, 80),
            word("NO", 153, 80),
            word("NO", 211, 80),
            word("50", 299, 80),
            word("Once", 314, 80),
            word("per", 336, 80),
            word("Ten", 349, 80),
            word("Dentures/Partials", 20, 92),
            word("Benefit", 314, 92),
            word("Years", 341, 92),
        ]]
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(pages, "Diagnostic"),
            "100",
        )
        self.assertEqual(
            imagen_row_form._frequency_limitation_for_category(pages, "Diagnostic"),
            "Once every 6 month of Date of Service",
        )
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(
                pages, "Prosth, Removable: Dentures/Partials"
            ),
            "50",
        )
        self.assertEqual(
            imagen_row_form._frequency_limitation_for_category(
                pages, "Prosth, Removable: Dentures/Partials"
            ),
            "Once per Ten Benefit Years",
        )

    def test_coverage_and_bone_graft_work_without_pre_auth(self):
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 20, "top": top}

        pages = [[
            word("Category", 20, 10),
            word("Ded.", 176, 10),
            word("Waived", 195, 10),
            word("%Coverage", 235, 10),
            word("Frequency", 283, 10),
            word("Age", 375, 10),
            word("Waiting", 535, 10),
            word("Diagnostic", 20, 40),
            word("YES", 176, 40),
            word("100", 260, 40),
            word("Twice", 283, 40),
            word("per", 310, 40),
            word("Benefit", 330, 40),
            word("Year", 360, 40),
            word("Code", 28, 80),
            word("Ded.", 176, 80),
            word("Waived", 195, 80),
            word("%Coverage", 244, 80),
            word("Frequency", 283, 80),
            word("Age", 375, 80),
            word("D7953", 32, 100),
            word("NO", 176, 100),
            word("70", 260, 100),
            word("Once", 283, 100),
            word("per", 310, 100),
            word("84", 330, 100),
            word("Month", 345, 100),
        ]]
        self.assertEqual(
            imagen_row_form._coverage_percent_for_category(pages, "Diagnostic"),
            "100",
        )
        self.assertEqual(
            imagen_row_form._frequency_limitation_for_category(pages, "Diagnostic"),
            "Twice per Benefit Year",
        )
        self.assertEqual(imagen_row_form._procedure_code_coverage(pages, "D7953"), "70")
        self.assertEqual(
            imagen_row_form._procedure_code_frequency(pages, "D7953"),
            "Once per 84 Month",
        )

    def test_bone_graft_works_when_pre_auth_wraps_waived(self):
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 20, "top": top}

        pages = [[
            word("Code", 20, 10),
            word("Pre-Auth", 153, 10),
            word("Ded.", 211, 10),
            word("%Coverage", 267, 10),
            word("Frequency", 314, 10),
            word("Age", 391, 10),
            word("Required", 153, 22),
            word("Waived", 211, 22),
            word("D7953", 32, 40),
            word("NO", 153, 40),
            word("NO", 211, 40),
            word("70", 295, 40),
            word("Once", 314, 40),
            word("per", 336, 40),
            word("site", 350, 40),
        ]]
        self.assertEqual(imagen_row_form._procedure_code_coverage(pages, "D7953"), "70")
        self.assertEqual(
            imagen_row_form._procedure_code_frequency(pages, "D7953"),
            "Once per site",
        )

class ImagenRowFormRoutesTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        from excel_comparison import app

        app.config["TESTING"] = True
        cls.client = app.test_client()

    def test_blank_form_is_empty_and_patient_link_is_separate(self):
        blank = self.client.get("/imagen-row")
        self.assertEqual(blank.status_code, 200)
        html = blank.get_data(as_text=True)
        self.assertIn('id="patient_name"', html)
        self.assertIn('id="ortho_lifetime_max"', html)
        self.assertIn("Ortho Lifetime Max", html)
        self.assertNotIn('type="hidden" id="ortho_lifetime_max"', html)
        self.assertIn('id="ortho_age_limits"', html)
        self.assertIn("Age Limits", html)
        self.assertNotIn('type="hidden" id="ortho_age_limits"', html)
        self.assertNotIn('value="Jane Doe"', html)
        self.assertNotIn("Blank Imagen Row Form", html)
        removed = self.client.get("/blank-imagen-row")
        self.assertEqual(removed.status_code, 404)
        linked = self.client.get("/imagen-row?patient_name=Jane+Doe&pms_payer=Aetna")
        linked_html = linked.get_data(as_text=True)
        self.assertIn("Jane Doe", linked_html)
        self.assertIn("Aetna", linked_html)

    def test_date_verified_defaults_to_today_in_browser_and_stays_editable(self):
        html = self.client.get("/imagen-row").get_data(as_text=True)
        self.assertIn("function defaultDateVerified()", html)
        # Rendered empty and not readonly, so the browser fills the local date
        # and the user can still change it.
        self.assertIn(
            'id="date_verified" name="date_verified" placeholder="MM/DD/YYYY" '
            'maxlength="10" inputmode="numeric" value="" autocomplete="off"',
            html,
        )
        self.assertNotIn('id="date_verified_picker" aria-label="Choose date" value="" disabled', html)

    def test_tab_goes_to_the_next_editable_or_empty_field(self):
        html = self.client.get("/imagen-row").get_data(as_text=True)
        self.assertIn("function tabTarget(from, back)", html)
        self.assertIn("if (input.readOnly || input.disabled) return false;", html)
        # Only empty fields once a PDF was read; Shift+Tab reaches them all.
        self.assertIn("const emptyOnly = !back && Boolean(lastReadPdfKey);", html)

    def test_dd_toolkit_is_a_pdf_source_with_fixed_payer(self):
        html = self.client.get("/imagen-row").get_data(as_text=True)
        self.assertIn('<option value="dd_toolkit">DD ToolKit</option>', html)
        self.assertIn('"dd_toolkit": "DD Toolkit"', html)
        self.assertEqual(
            imagen_row_form.pdf_source_from_form({"pdf_source": "DD_TOOLKIT"}),
            imagen_row_form.PDF_SOURCE_DD_TOOLKIT,
        )
        self.assertIs(
            imagen_row_form.pdf_reader_for_source(imagen_row_form.PDF_SOURCE_DD_TOOLKIT),
            imagen_row_form.extract_dd_toolkit_fields_from_pdf_bytes,
        )
        self.assertEqual(
            imagen_row_form.pms_payer_pdf_notice(
                "DD Michigan", "UCCI INN", imagen_row_form.PDF_SOURCE_DD_TOOLKIT
            ),
            "",
        )
        self.assertEqual(
            imagen_row_form.ev_required_field_keys(imagen_row_form.PDF_SOURCE_DD_TOOLKIT),
            imagen_row_form.DD_TOOLKIT_EV_FORM_FIELD_KEYS,
        )
        self.assertNotIn("plan_id", imagen_row_form.DD_TOOLKIT_EV_FORM_FIELD_KEYS)

    def test_dd_toolkit_member_alternate_id(self):
        self.assertEqual(
            imagen_row_form._dd_toolkit_member_alternate_id(
                "All Family Members Member Alternate ID: 938196684\nPatient Name"
            ),
            "938196684",
        )
        self.assertEqual(imagen_row_form._dd_toolkit_member_alternate_id("Member ID: 1"), "")

    def test_dd_toolkit_mailing_address_right_column(self):
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 5 * len(text), "top": top}

        words = []
        for text, x0, top in (
            ("Eligibility", 40, 68), ("Claims", 330, 68), ("Mailing", 359, 68),
            ("Address", 391, 68),
            ("Member", 40, 86), ("Name:", 80, 86), ("Delta", 396, 86), ("Dental", 417, 86),
            ("Patient", 40, 95), ("P.O.", 395, 95), ("Box", 414, 95), ("9085", 431, 95),
            ("Client", 40, 104), ("Farmington", 395, 104), ("Hills,", 440, 104),
            ("MI", 462, 104), ("48333-9085", 475, 104), ("(800)", 530, 104),
            ("524-0149", 555, 104),
            ("Payer", 329, 122), ("ID", 354, 122), ("DDPMI,", 396, 122),
        ):
            # Real rows are not stored left to right (top jitter).
            words.append(word(text, x0, top + (0.4 if text == "Claims" else 0)))
        words.reverse()
        self.assertEqual(
            imagen_row_form._dd_toolkit_mailing_address([[], words]),
            "P.O. Box 9085, Farmington Hills, MI 48333-9085",
        )
        self.assertEqual(imagen_row_form._dd_toolkit_mailing_address([[]]), "")

    def test_dd_toolkit_client_fields_and_eligible_date(self):
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 5 * len(text), "top": top}

        words = [
            word(text, x0, top)
            for text, x0, top in (
                ("Client", 20, 104), ("Name:", 44, 104), ("KUKA", 110, 104),
                ("US", 138, 104), ("Holdings", 152, 104), ("Company", 195, 104),
                ("LLC", 235, 104), ("Farmington", 395, 104), ("Hills,", 450, 104),
                ("Client", 20, 113), ("Number:", 44, 113), ("5337-0009", 110, 113),
                ("Currently", 20, 131), ("Eligible:", 70, 131), ("Yes", 110, 131),
                ("as", 128, 131), ("of", 140, 131), ("11/0", 152, 131), ("I", 174, 131),
                ("/2022", 181, 131), ("Contact", 329, 131),
            )
        ]
        value = imagen_row_form._dd_toolkit_label_value
        self.assertEqual(value([words], "Client Name"), "KUKA US Holdings Company LLC")
        self.assertEqual(value([words], "Client Number"), "5337-0009")
        eligible = value([words], "Currently Eligible")
        self.assertEqual(eligible, "Yes as of 11/0 I /2022")
        self.assertEqual(imagen_row_form._dd_toolkit_eligible_since(eligible), "11/01/2022")
        self.assertEqual(imagen_row_form._dd_toolkit_eligible_since("No"), "")

    def test_dd_toolkit_used_max_general_row(self):
        text = (
            "Maximum Individual (used/max) Family (used/max)\n"
            "General $ 90.40 I$ 1800.00\n"
            "Orthodontic $ 0.00 I$ 1500.00\n"
            "Deductible Individual (met/ded) Family (met/ded)\n"
            "General $ 50.00 I$ 50.00 $ 100.00/$ 150.00\n"
        )
        used_max = imagen_row_form._dd_toolkit_used_max
        self.assertEqual(used_max(text, "Maximum"), ("$90.40", "$1800.00"))
        self.assertEqual(used_max(text, "Maximum", "Orthodontic"), ("$0.00", "$1500.00"))
        self.assertEqual(used_max(text, "Deductible"), ("$50.00", "$50.00"))
        self.assertEqual(
            used_max(text, "Deductible", column="family"), ("$100.00", "$150.00")
        )
        # The Maximum row prints no Family pair.
        self.assertEqual(used_max(text, "Maximum", column="family"), ("", ""))
        self.assertEqual(used_max("General $ 1.00 / $ 2.00", "Maximum"), ("", ""))

    def test_dd_toolkit_deductible_applies_to_column(self):
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 5 * len(text), "top": top}

        rows = (
            (265, (("Maximum", 23), ("Individual", 251), ("(used/max)", 293))),
            # Maximum table "applies to": used only for table="maximum".
            (309, (("applies", 289), ("to", 317), ("Benefit", 507), ("Periods", 536))),
            (321, (("on", 206), ("all", 217), ("services.", 229))),
            (402, (("Deductible", 23), ("Individual", 255), ("(met/ded)", 294))),
            (415, (("General", 23), ("$", 262), ("50.00", 269))),
            (432, (("applies", 289), ("to", 317), ("Benefit", 507), ("Periods", 536))),
            (444, (("PPO", 23), ("Dentist", 42), ("The", 206), ("Deductible", 222),
                   ("does", 264), ("not", 283), ("apply", 297), ("to", 319),
                   ("preventive", 382), ("services,", 423))),
            (453, (("Premier", 23), ("Dentist", 54), ("X-rays,", 373), ("and", 435))),
            (462, (("Nonparticipating", 23), ("Dentist", 86), ("General", 138),
                   ("orthodontic", 206), ("services.", 250), ("01/01/2026", 488))),
            (484, (("Based", 134), ("on", 156))),
        )
        words = [word(text, x0, top) for top, items in rows for text, x0 in items]
        self.assertEqual(
            imagen_row_form._dd_toolkit_deductible_applies_to([words]),
            "The Deductible does not apply to preventive services, X-rays, and "
            "orthodontic services.",
        )
        self.assertEqual(
            imagen_row_form._dd_toolkit_deductible_applies_to([words], "maximum"),
            "on all services.",
        )
        self.assertEqual(imagen_row_form._dd_toolkit_deductible_applies_to([[]]), "")

    def test_dd_toolkit_code_percent_in_benefit_breakdown(self):
        text = (
            "Benefit Breakdown\n"
            "Preventive\n"
            "DlllO Cleaning 100% NIA\n"
            "]D0120 I Oral Exam 70% I NIA\n"
            "[D1351 I Sealant 90% NIA\n"
            "I D7140 I Extraction 80% NIA\n"
            "D9230 Nitrous Not Covered NIA\n"
            "Member Details&Benafitsas\n"
            "D2751\n60\n"
        )
        percent = imagen_row_form._dd_toolkit_code_percent
        self.assertEqual(percent(text, "D1110"), "100%")
        self.assertEqual(percent(text, "D1351"), "90%")
        self.assertEqual(percent(text, "D0120"), "70%")
        self.assertEqual(percent(text, "D7140"), "80%")
        self.assertEqual(percent(text, "D9230"), "Not Covered")
        # Codes after Member Details (Coverages search) are not read.
        self.assertEqual(percent(text, "D2751"), "")

    def test_dd_toolkit_notes_under_heading_with_columns(self):
        text = (
            "Benefit Breakdown\n"
            "Diagnostic % Waiting Period Met Date\n"
            "]D0120 I Oral Exam 100% I NIA\n"
            "mbb_2026 Page 1\n"
            "Patient Name: DIANE L MEYER Client/Sub-Client#: 5337-0009\n"
            "D0140 Oral Exam 100% NIA\n"
            "• Oral examinations are payable twice per calendar year.\n"
            "Preventive\n"
            "• Prophylaxes are payable twice per calendar year.\n"
        )
        self.assertEqual(
            imagen_row_form._dd_toolkit_section_notes(text, "Diagnostic"),
            ["Oral examinations are payable twice per calendar year."],
        )

    def test_dd_toolkit_fmx_pano_shared_from_notes(self):
        shared = imagen_row_form._dd_toolkit_fmx_pano_shared
        self.assertEqual(
            shared([
                "Full mouth x-rays (which include bitewing x-rays) or a panorex are "
                "payable once in any three year period."
            ]),
            "Yes",
        )
        self.assertEqual(
            shared([
                "Full mouth x-rays are payable once in any three year period.",
                "Panoramic x-rays are payable once in five years.",
            ]),
            "No",
        )
        self.assertEqual(shared([]), "")

    def test_dd_toolkit_pa_limitation_from_notes(self):
        pa = imagen_row_form._dd_toolkit_pa_limitation
        self.assertEqual(
            pa(["Full mouth x-rays or a panorex are payable once in three years."]),
            "No Frequency",
        )
        self.assertEqual(
            pa(["Full mouth x-rays once in three years.", "Periapical x-rays: 4 per year."]),
            "Periapical x-rays: 4 per year.",
        )

    def test_dd_toolkit_note_age_limit(self):
        age = imagen_row_form._dd_toolkit_note_age_limit
        self.assertEqual(
            age("Fluoride treatments are payable once per calendar year for age 18 and under."),
            "18",
        )
        self.assertEqual(age("Fluoride is payable for children under age 19."), "18")
        self.assertEqual(age("Fluoride is payable twice a year."), "Fluoride is payable twice a year.")

    def test_dd_toolkit_note_ages(self):
        ages = imagen_row_form._dd_toolkit_note_ages
        self.assertEqual(
            ages(
                "Sealants are payable for the first permanent molars for age 8 and "
                "under; second permanent molars for age 13 and under; limited to once "
                "per tooth per three-year period."
            ),
            "8 / 13",
        )
        self.assertEqual(ages("Sealants are payable under age 16."), "15")
        self.assertEqual(ages("Sealants are covered."), "")

    def test_dd_toolkit_perm_molars(self):
        molars = imagen_row_form._dd_toolkit_perm_molars
        self.assertEqual(
            molars(
                "Sealants are payable for the first permanent molars for age 8 and "
                "under; second permanent molars for age 13 and under."
            ),
            "first permanent molars for age 8 and under; "
            "second permanent molars for age 13 and under",
        )
        self.assertEqual(
            molars(
                "Sealants are payable for first and second permanent molars for age 15 "
                "and under, limited to once per tooth per three-year period."
            ),
            "first and second permanent molars for age 15 and under",
        )
        self.assertEqual(molars("Sealants on permanent molars only."), "permanent molars")
        self.assertEqual(molars("Sealants are covered."), "")

    def test_dd_toolkit_frequency_clause(self):
        clause = imagen_row_form._dd_toolkit_frequency_clause
        self.assertEqual(
            clause(
                "Sealants are payable for the first permanent molars for age 8 and "
                "under; second permanent molars for age 13 and under; limited to once "
                "per tooth per three-year period."
            ),
            "once per tooth per three-year period",
        )
        self.assertEqual(clause("Sealants are covered."), "Sealants are covered.")

    def test_dd_toolkit_section_notes_stop_at_next_table(self):
        text = (
            "Benefit Breakdown\n"
            "Endodontics\n"
            "I\n"
            "D3310 Root Canal 80% NIA\n"
            "mbb_20261215 _DOT Page 2\n"
            "Patient Name: DIANE L MEYER Client/Sub-Client#: 5337-0009\n"
            "Periodontics\n"
            "D4341 Perio 80% NIA\n"
            "• Root planing is payable once per quadrant in 24 months.\n"
            "Member Details\n"
        )
        notes = imagen_row_form._dd_toolkit_section_notes
        self.assertEqual(notes(text, "Endodontics"), [])
        self.assertEqual(
            notes(text, "Periodontics"),
            ["Root planing is payable once per quadrant in 24 months."],
        )

    def test_dd_toolkit_coverage_code_value(self):
        text = (
            "Coverages A\n"
            "D6010,D7953,D4346 FIND\n"
            "Medical Surgical Procedures\n€\n80\n"
            "D7953\nNot Covered\n"
            "D4346\n80\n"
        )
        value = imagen_row_form._dd_toolkit_coverage_code_value
        self.assertEqual(value(text, "D7953"), "Not Covered")
        self.assertEqual(value(text, "D4346"), "80%")
        self.assertEqual(value(text, "D6010"), "")
        self.assertEqual(value("D7953\n80\n", "D7953"), "")

    def test_dd_toolkit_code_percent_not_covered(self):
        text = "Benefit Breakdown\nPeriodontics\nD4381 Perio Not Covered NIA\nMember Details\n"
        self.assertEqual(imagen_row_form._dd_toolkit_code_percent(text, "D4381"), "Not Covered")

    def test_dd_toolkit_arestin_limitation(self):
        limitation = imagen_row_form._dd_toolkit_arestin_limitation
        self.assertEqual(
            limitation(["Root planing is payable once per quadrant in 24 months."]),
            "No info on web",
        )
        self.assertEqual(
            limitation(["Arestin (D4381) is payable once per tooth per 12 months."]),
            "once per tooth per 12 months",
        )

    def test_dd_toolkit_paid_at_prep_or_seat(self):
        text = (
            "Benefit Breakdown\n"
            "Prosthodontics\n"
            "Delta Dental pays for something else.\n"
            "Orthodontic Services\n"
            "D8080 Ortho 50% NIA\n"
            "Orthodontic age limit for this patient is covered for age 18 and under\n"
            "Delta Dental pays for crowns, bridges, full and partial dentures based on\n"
            "the seat/delivery date of the permanent appliance.\n"
            "X-rays are required when submitting claims.\n"
            "Member Details\n"
        )
        self.assertEqual(
            imagen_row_form._dd_toolkit_paid_at_prep_or_seat(text),
            "Delta Dental pays for crowns, bridges, full and partial dentures based on "
            "the seat/delivery date of the permanent appliance.",
        )
        self.assertEqual(imagen_row_form._dd_toolkit_paid_at_prep_or_seat("Benefit Breakdown\n"), "")

    def test_dd_toolkit_quads_per_day(self):
        quads = imagen_row_form._dd_toolkit_quads_per_day
        text = (
            "Benefit Breakdown\n"
            "Orthodontic Services\n"
            "D8080 Ortho 50% NIA\n"
            "X-rays are required when submitting claims for fixed bridges. X-rays will\n"
            "only be returned if sent with a self-addressed stamped envelope.\n"
            "Member Details\n"
        )
        self.assertEqual(quads(text), "No info on web")
        self.assertEqual(
            quads(text.replace(
                "fixed bridges.", "fixed bridges. Two quadrants of root planing are allowed per day."
            )),
            "Two quadrants of root planing are allowed per day.",
        )
        self.assertEqual(quads("Benefit Breakdown\n"), "")
        self.assertEqual(
            quads(text.replace(
                "Member Details\n",
                "Scaling is limited to two quads per day.\nMember Details\n",
            )),
            "Scaling is limited to two quads per day.",
        )

    def test_dd_toolkit_ortho_max_age(self):
        text = (
            "Ortho Information A\n"
            "PPO Dentist - Ortho Age Limit\n"
            "Name Max Age Min Age Rule\n"
            "Minor 18 0 Birth Day\n"
            "IRS 19 0 Birth Day\n"
            "Ortho Payment Schedule\n"
        )
        age = imagen_row_form._dd_toolkit_ortho_max_age
        self.assertEqual(age(text), "19")
        self.assertEqual(age(text, "Minor"), "18")
        self.assertEqual(age("Name Max Age\nIRS 19 0\n"), "")

    def test_dd_toolkit_office_visit(self):
        def words(y, *items):
            return [
                {"text": text, "x0": x, "x1": x + 5 * len(text), "top": y, "bottom": y + 8}
                for text, x in items
            ]
        page = (
            words(10, ("Office", 20), ("Visit", 46), ("is", 135))
            + words(30, ("Exam", 29), ("Yes", 164), ("Bitewings", 314), ("No", 451),
                    ("Payment", 480), ("was", 514), ("issued", 530), ("on", 555))
            + words(42, ("service", 480), ("date", 508), ("of05/18/2026", 525))
            + words(54, ("Adult", 29), ("Cleaning", 52), ("No", 165), ("Payment", 194),
                    ("was", 228), ("issued", 245))
            + words(66, ("on", 195), ("service", 206), ("dates", 233), ("of", 254),
                    ("Full", 314), ("Mouth", 331), ("X-rays", 358), ("Yes", 449))
            + words(78, ("12/05/2026,05/18/2026", 195))
            + words(90, ("Benefit", 20), ("Breakdown", 60))
        )
        visit = imagen_row_form._dd_toolkit_office_visit([page])
        self.assertEqual(visit["exam"], "Yes")
        self.assertEqual(visit["bitewings"], "No Payment was issued on service date of 05/18/2026")
        self.assertEqual(
            visit["adult cleaning"],
            "No Payment was issued on service dates of 12/05/2026, 05/18/2026",
        )
        self.assertEqual(visit["full mouth x-rays"], "Yes")

    def test_dd_toolkit_network(self):
        network = imagen_row_form._dd_toolkit_network
        self.assertEqual(
            network("Network: Premier Dentist Birthdate: 01/23/1970 —— Relationship: Spouse"),
            "Premier Dentist",
        )
        self.assertEqual(network("Network: PPO Dentist\nEligibility: Active"), "PPO Dentist")
        self.assertEqual(network("Networks\nPRINT ALL"), "")

    def test_output_pdf_dd_toolkit_note(self):
        import pdfplumber

        note = "This carrier does not provide information on call to TPA caller."
        for variant in ("bv", "ev"):
            toolkit = imagen_row_form.build_output_pdf_bytes(
                {}, variant=variant, source="dd_toolkit"
            )
            with pdfplumber.open(io.BytesIO(toolkit)) as pdf:
                text = " ".join(page.extract_text() or "" for page in pdf.pages)
                if variant == "ev":
                    self.assertEqual(len(pdf.pages), 1)
            self.assertIn(note, " ".join(text.split()))
            for source in ("", "denticon", "metlife", "dd_ins"):
                other = imagen_row_form.build_output_pdf_bytes(
                    {}, variant=variant, source=source
                )
                with pdfplumber.open(io.BytesIO(other)) as pdf:
                    text = " ".join(page.extract_text() or "" for page in pdf.pages)
                self.assertNotIn("TPA caller", text)

    def test_dd_toolkit_d4910_combined(self):
        combined = imagen_row_form._dd_toolkit_d4910_combined
        self.assertEqual(
            combined(["Prophylaxes (cleanings) and periodontal maintenance are payable "
                      "twice per calendar year combined."]),
            "Yes",
        )
        self.assertEqual(
            combined(["Prophylaxes (cleanings) are payable twice per calendar year; "
                      "additional cleanings for high-risk patients."]),
            "No",
        )
        self.assertEqual(
            combined(["Prophylaxes (cleanings) are payable twice per calendar year.",
                      "Space maintainers are payable once per area."]),
            "No info on web",
        )

    def test_dd_toolkit_perio_maint_limitation(self):
        limitation = imagen_row_form._dd_toolkit_perio_maint_limitation
        self.assertEqual(
            limitation(["Prophylaxes (cleanings) and periodontal maintenance are payable "
                        "twice per calendar year combined."]),
            "twice per calendar year combined",
        )
        self.assertEqual(
            limitation(["Prophylaxes (cleanings) are payable twice per calendar year; "
                        "additional cleanings for high-risk patients."]),
            "No Frequency",
        )
        self.assertEqual(
            limitation(["Prophylaxes (cleanings) are payable twice per calendar year."]),
            "No info on web",
        )

    def test_dd_toolkit_used_max_row_stays_in_its_table(self):
        # First pass lost the shaded Deductible row; the second pass has it.
        text = (
            "Maximum Individual (used/max) Family (used/max)\n"
            "General $ 152.00 /$ 1000.00\n"
            "applies to Benefit Periods\n"
            "Deductible Individual (met/ded) Family (met/ded)\n"
            "applies to Benefit Periods\n"
            "Maximum Individual (used/max) Family (used/max)\n"
            "General $ 152.00 /$ 1000.00\n"
            "applies to Benefit Periods\n"
            "Deductible Individual (met/ded) Family (met/ded)\n"
            "General $ 0.00 / $ 50.00 S$ 0.00 / $ 150.00\n"
            "applics to Benefit Periods\n"
        )
        used_max = imagen_row_form._dd_toolkit_used_max
        self.assertEqual(used_max(text, "Deductible"), ("$0.00", "$50.00"))
        self.assertEqual(used_max(text, "Deductible", column="family"), ("$0.00", "$150.00"))
        self.assertEqual(used_max(text, "Maximum"), ("$152.00", "$1000.00"))

    def test_dd_toolkit_section_notes_skip_ocr_garbage_and_ocr_bullets(self):
        text = (
            "Benefit Breakdown\n"
            "Preventive\n"
            "Dionne id\n"
            "* Prophylaxes (cleanings) are payable twice per calendar year.\n"
            "¢ Fluoride treatments are payable twice per calendar year.\n"
            "Bitewing Radiographs\n"
            "Endodontics\n"
            "Periodontics\n"
            "e Root planing is payable once per quadrant.\n"
            "Member Details\n"
        )
        notes = imagen_row_form._dd_toolkit_section_notes
        self.assertEqual(
            notes(text, "Preventive"),
            [
                "Prophylaxes (cleanings) are payable twice per calendar year.",
                "Fluoride treatments are payable twice per calendar year.",
            ],
        )
        self.assertEqual(notes(text, "Endodontics"), [])
        self.assertEqual(notes(text, "Periodontics"), ["Root planing is payable once per quadrant."])

    def test_dd_toolkit_code_percent_ocr_lookalikes(self):
        text = (
            "Benefit Breakdown\n"
            "DILI0 Cleaning 100% N/A\n"
            "1D2740 Crown 50% N/A\n"
            "DS5110 Denture 50% N/A\n"
            "b2920 Recement 80% NIA\n"
            "'D2140 Amalgam | 80% N/A\n"
            "0120 Oral Exam 100% N/A\n"
            "D239] Resin 80% N/A\n"
            "Member Details\n"
        )
        percent = imagen_row_form._dd_toolkit_code_percent
        self.assertEqual(percent(text, "D1110"), "100%")
        self.assertEqual(percent(text, "D2740"), "50%")
        self.assertEqual(percent(text, "D5110"), "50%")
        self.assertEqual(percent(text, "D2920"), "80%")
        self.assertEqual(percent(text, "D2140"), "80%")
        self.assertEqual(percent(text, "D0120"), "100%")
        self.assertEqual(percent(text, "D2391"), "80%")

    def _mapped_doc(self, text, pages=None):
        return imagen_row_form._MappedDocument.from_text(text, pages)

    def _mapped(self, rule, text, pages=None, values=None):
        reader = imagen_row_form._MAPPED_RULES[rule["type"]]
        value = reader(self._mapped_doc(text, pages), rule, values or {})
        return imagen_row_form._mapped_apply_post(value, rule, values or {})

    def test_mapped_f_numbers_cover_the_form(self):
        keys = imagen_row_form.IMAGEN_F_FIELD_KEYS
        self.assertEqual(sorted(keys), list(range(1, 100)))
        self.assertEqual(keys[1], "group_name")
        self.assertEqual(keys[23], "periodic_exams")
        self.assertEqual(keys[24], "periodic_exams_limitations")
        self.assertEqual(keys[98], "_override_pms_subscriber_id")

    def test_mapped_label_and_post_steps(self):
        text = (
            "Group Name: OSF Healthcare System\n"
            "Current Benefit Period: 01/01/2026-12/31/2026\n"
            "Termination Date:\n"
            "Missing Tooth Clause: N\n"
        )
        self.assertEqual(self._mapped({"type": "label", "label": "Group Name"}, text), "OSF Healthcare System")
        self.assertEqual(self._mapped({"type": "label", "label": "Termination Date"}, text), "")
        self.assertEqual(
            self._mapped(
                {
                    "type": "label",
                    "label": "Current Benefit Period",
                    "extract": r"(\d{2}/\d{2})/\d{4}\s*-\s*(\d{2}/\d{2})/\d{4}",
                    "extract_template": "{1} - {2}",
                },
                text,
            ),
            "01/01 - 12/31",
        )
        self.assertEqual(
            self._mapped({"type": "label", "label": "Missing Tooth Clause", "map": {"N": "No MTC"}}, text),
            "No MTC",
        )

    def test_mapped_table_row_money_and_occurrence(self):
        text = (
            "Benefit Maximum Information\n"
            "Individual Individual $1500.0 $1500.0 $1500.0 $112.0 $112.0 $112.0 $1388.0 $1388.0 $1388.0\n"
            "Individual Individual $2000.0 $2000.0 $2000.0 $0.0 $0.0 $0.0 $2000.0 $2000.0 $2000.0\n"
        )
        rule = {"type": "table_row", "after": "Benefit Maximum", "row": "Individual",
                "pick": "money", "index": 6, "money": True}
        self.assertEqual(self._mapped(rule, text), "$1388.00")
        self.assertEqual(self._mapped(dict(rule, occurrence=2, index=0), text), "$2000.00")
        self.assertEqual(self._mapped(dict(rule, occurrence=3), text), "")

    def test_mapped_table_rows_where(self):
        text = (
            "Covered Benefits\n"
            "Crown Services 50% 50% 50% Yes Yes Yes N/A\n"
            "Orthodontic Services 50% 50% 50% No No No N/A\n"
            "Diagnostic & Preventive Services - incl 100% 100% 100% No No No N/A\n"
            "Commonly Requested Frequencies and Limitations\n"
            "Other 50% No\n"
        )
        rule = {"type": "table_rows_where", "after": "^Covered Benefits",
                "before": "Commonly Requested", "pick": "yes_no", "equals": "No",
                "template": "Does not apply to: {value}"}
        self.assertEqual(
            self._mapped(rule, text),
            "Does not apply to: Orthodontic Services, Diagnostic & Preventive Services",
        )

    def test_mapped_code_percent_class_header_and_not_found(self):
        text = (
            "CODE(s) SEARCH\n"
            " Complex Oral Surgery Services\n"
            "80% No N/A N/A\n"
            "Code Description Copay $\n"
            "D7210 EXTRACTION ERU TOOTH\n"
            "Implant Body, Supported Crowns and\n"
            "Pros, and Services 50% No N/A N/A\n"
            "D6010 SURG PLACEMENT IMPLANT BODY\n"
            " Diagnostic & Preventive Services\n"
            "100% Yes N/A N/A\n"
            "D1110 PROPHYLAXIS - ADULT\n"
            "D1120 PROPHYLAXIS - CHILD\n"
        )
        rule = {"type": "code_percent", "after": r"CODE\(s\) SEARCH", "not_found": "Not Covered"}
        self.assertEqual(self._mapped(dict(rule, code="D7210"), text), "80%")
        self.assertEqual(self._mapped(dict(rule, code="D6010"), text), "50%")
        self.assertEqual(self._mapped(dict(rule, code="D7140"), text), "Not Covered")
        self.assertEqual(self._mapped(dict(rule, codes=["D1110", "D1120"]), text), "100%")
        self.assertEqual(
            self._mapped(dict(rule, codes=["D1110", "D7210"]), text), "D1110-100%, D7210-80%"
        )
        same_line = {"type": "code_percent", "code": "D2740", "strategy": "same_line"}
        self.assertEqual(self._mapped(same_line, "D2740 Crown 50% N/A\n"), "50%")

    def test_mapped_column_uses_heading_centres_and_wrapped_rows(self):
        def words(y, *items):
            return [{"text": t, "x0": x0, "x1": x1, "top": y, "bottom": y + 8} for t, x0, x1 in items]
        page = (
            words(10, ("Procedure", 66, 107), ("Frequency", 223, 265), ("Age", 395, 412),
                  ("Limit", 414, 434), ("Next", 508, 527), ("Available", 529, 566))
            + words(30, ("Full", 36, 51), ("Mouth/Panoramic", 53, 125), ("X-", 127, 136),
                    ("1/36", 208, 225), ("rolling", 227, 252), ("month", 254, 280),
                    ("N/A", 406, 423), ("12/20/2026", 514, 560))
            + words(42, ("Rays", 77, 96))
            + words(60, ("Crowns", 71, 101), ("1/5", 214, 226), ("rolling", 229, 254),
                    ("year", 256, 273), ("Crowns", 348, 378), ("16+,", 380, 395),
                    ("per", 518, 531), ("tooth", 534, 556))
            + words(80, ("Periodontal", 48, 94), ("Scaling", 96, 125), ("1/24", 208, 225),
                    ("N/A", 406, 423), ("per", 492, 506), ("quadrant;", 508, 546))
            + words(92, ("quadrants", 500, 540), ("per", 542, 556), ("visit", 558, 574))
        )
        columns = ["Procedure", "Frequency", "Age Limit", "Next Available"]
        rule = {"type": "column", "columns": columns}
        self.assertEqual(
            self._mapped(dict(rule, row="Full Mouth", column="Frequency"), "", [page]),
            "1/36 rolling month",
        )
        self.assertEqual(
            self._mapped(dict(rule, row="Crowns", column="Frequency"), "", [page]), "1/5 rolling year"
        )
        self.assertEqual(
            self._mapped(dict(rule, row="Periodontal Scaling", column="Next Available"), "", [page]),
            "per quadrant; quadrants per visit",
        )
        self.assertEqual(
            self._mapped(dict(rule, row="Full Mouth/Panoramic", column="Frequency",
                              found="Yes", missing="No"), "", [page]),
            "Yes",
        )
        self.assertEqual(
            self._mapped(dict(rule, row="Implants", column="Frequency", missing="No"), "", [page]),
            "No",
        )
        self.assertEqual(
            self._mapped(dict(rule, row="Crowns", column=["Age Limit", "Next Available"]), "", [page]),
            "Crowns 16+,; per tooth",
        )

    def test_mapped_switch_reads_an_earlier_field(self):
        rule = {"type": "switch", "field": "F50", "cases": {"Not Covered": "Not Covered"},
                "else": "No info on web"}
        self.assertEqual(
            self._mapped(rule, "", values={"surgical_extraction_d7210": "Not Covered"}), "Not Covered"
        )
        self.assertEqual(
            self._mapped(rule, "", values={"surgical_extraction_d7210": "80%"}), "No info on web"
        )

    def test_mapped_left_aligned_column_with_start_rule_and_bullets(self):
        def words(y, *items):
            return [{"text": t, "x0": x0, "x1": x0 + 30, "top": y, "bottom": y + 8} for t, x0 in items]
        page = (
            words(10, ("Service", 10), ("Network", 100), ("Category", 160), ("Coinsurance", 230),
                  ("Message**", 300), ("Last", 600), ("Visit*", 630))
            + words(30, ("Cleanings/Prophy", 10), ("In-", 100), ("Preventive", 160), ("100%", 230),
                    ("•", 300), ("Prophylaxis", 310), ("is", 350), ("covered", 370), ("12/04/2026", 600))
            + words(42, ("laxis", 10), ("Network", 100), ("once", 300), ("in", 340), ("any", 360),
                    ("6", 380), ("month", 400), ("period.", 440))
            + words(54, ("Preventive", 160), ("100%", 230), ("•", 300), ("Adult", 310), ("age", 350),
                    ("12.", 380))
            + words(66, ("Other", 10), ("Basic", 40), ("•", 300), ("Occlusal", 310), ("guard", 360),
                    ("(D9944).", 400))
            + words(78, ("•", 300), ("Covered", 310), ("once", 360), ("per", 400), ("lifetime.", 430))
        )
        columns = ["Service", "Network", "Category", "Coinsurance", "Message**", "Last Visit*"]
        rule = {"type": "column", "columns": columns, "align": "left",
                "starts": "[^\\t]+\\t(?:In-|\\t\\t\\t•)"}
        self.assertEqual(
            self._mapped(dict(rule, row="Cleanings", column="Coinsurance", extract=r"(\d{1,3}%)"), "", [page]),
            "100%",
        )
        self.assertEqual(
            self._mapped(dict(rule, row="Cleanings", column="Message**", bullet="Prophylaxis",
                              frequency=True, default="No Frequency"), "", [page]),
            "once in any 6 month period",
        )
        self.assertEqual(
            self._mapped(dict(rule, row="Cleanings", column="Message**", bullet="Adult",
                              frequency=True, default="No Frequency"), "", [page]),
            "No Frequency",
        )
        self.assertEqual(
            self._mapped(dict(rule, row="Other Basic", column="Message**", bullet="D9944",
                              bullet_next=1, frequency=True), "", [page]),
            "once per lifetime",
        )
        self.assertEqual(
            self._mapped(dict(rule, row="Cleanings", column="Last Visit*"), "", [page]), "12/04/2026"
        )

    def test_mapped_times_field_contains_map_and_waiting_from_dates(self):
        rule = {"type": "fixed", "value": "3 per family", "times_field": "F8"}
        self.assertEqual(self._mapped(rule, "", values={"individual_deductible": "$50.00"}), "$150.00")
        self.assertEqual(self._mapped(rule, "", values={}), "")
        mapped = {"type": "fixed", "value": "is not covered", "contains_map": {"not": "Not Covered"},
                  "else": "Covered"}
        self.assertEqual(self._mapped(mapped, ""), "Not Covered")
        self.assertEqual(self._mapped(dict(mapped, value="is covered"), ""), "Covered")
        waiting = {"type": "waiting_from_dates", "after": "^Name Relationship Prev"}
        text = "Name Relationship Prev Basic Major\nSmith Wife 01/01/26 01/01/26 01/01/26\n"
        self.assertEqual(self._mapped(waiting, text), "No")
        text = "Name Relationship Prev Basic Major\nSmith Wife 01/01/26 07/01/26 01/01/27\n"
        self.assertEqual(self._mapped(waiting, text), "Yes - 6 months, 12 months")

    def test_network_choice_reads_in_or_out(self):
        choice = imagen_row_form.network_choice
        for text in ("In", "in", "IN-NETWORK", "In Network", " in "):
            self.assertEqual(choice(text), "in", text)
        for text in ("Out", "out", "Out of Network", "OUT-NETWORK", "OON"):
            self.assertEqual(choice(text), "out", text)
        for text in ("", "Premier", "within", "x"):
            self.assertEqual(choice(text), "", text)

    def test_network_status_is_normalized_for_network_sources(self):
        normalize = imagen_row_form.normalize_network_status
        self.assertEqual(
            normalize({"provider_network_status": "in"}, "guardian")["provider_network_status"],
            "In-Network",
        )
        self.assertEqual(
            normalize({"provider_network_status": "OUT network"}, "guardian")["provider_network_status"],
            "Out-of-Network",
        )
        self.assertEqual(
            normalize({"provider_network_status": "Premier"}, "guardian")["provider_network_status"],
            "Premier",
        )
        self.assertEqual(
            normalize({"provider_network_status": "in"}, "dd_il")["provider_network_status"], "in"
        )

    def test_mapped_rule_network_override(self):
        rule = {"type": "fixed", "value": "90% 80%", "extract": r"(\d{1,3}%)",
                "network": {"out": {"extract": r"\d{1,3}%\s+(\d{1,3}%)"}}}
        pick = imagen_row_form._mapped_rule_for_network
        self.assertEqual(self._mapped(pick(rule, "in"), ""), "90%")
        self.assertEqual(self._mapped(pick(rule, ""), ""), "90%")
        self.assertEqual(self._mapped(pick(rule, "out"), ""), "80%")

    def _guardian(self, number, text, pages=None, network="in", values=None):
        rule = imagen_row_form.CARRIER_MAPPINGS["guardian"]["fields"]["F%d" % number]
        rule = imagen_row_form._mapped_rule_for_network(rule, network)
        return self._mapped(rule, text, pages, values)

    def test_guardian_deductibles_stay_in_their_table(self):
        maximums = "Plan maximums\nDental Out of network $1,000.00 $676.00\nIn network $1,500.00 $1,176.00\n"
        # Only Out-of-network deductibles listed, family as an amount.
        text = (
            "Deductibles\nIndividual Out of\n$50.00 Yes $40.00\nDental network\nOut of\n"
            "Family Dental $150.00 Yes $140.00\nnetwork\n" + maximums
        )
        for number in (8, 9, 10, 11):
            self.assertEqual(self._guardian(number, text), "No Ded", number)
            self.assertEqual(self._guardian(number, maximums), "", number)
        self.assertEqual(self._guardian(12, text), "Basic & Major only")
        self.assertEqual(self._guardian(8, text, network="out"), "$50.00")
        self.assertEqual(self._guardian(9, text, network="out"), "$40.00")
        self.assertEqual(self._guardian(10, text, network="out"), "$150.00")
        self.assertEqual(self._guardian(11, text, network="out"), "$140.00")
        self.assertEqual(self._guardian(12, text, network="out"), "Basic & Major only")
        self.assertEqual(self._guardian(90, text), "Ded does not apply to Ortho")
        ortho = text.replace("Plan maximums", "Orthodontic In network $100.00 No $100.00\nPlan maximums")
        self.assertEqual(self._guardian(90, ortho), "")
        # Both networks listed, family as a member count.
        text = (
            "Deductibles\nIndividual Out of\n$75.00 No $75.00\nDental network\n"
            "In network $50.00 Yes $25.00\nOut of\nFamily Dental 3 per family No 3\nnetwork\n"
            "In network 3 per family Yes 2\n" + maximums
        )
        values = {"individual_deductible": "$50.00", "individual_deductible_met": "$25.00"}
        self.assertEqual(self._guardian(8, text), "$50.00")
        self.assertEqual(self._guardian(10, text, values=values), "$150.00")
        # Members still open x the individual deductible, not x its remaining amount.
        self.assertEqual(self._guardian(11, text, values=values), "$100.00")
        self.assertEqual(self._guardian(12, text), "Basic & Major only")
        self.assertEqual(self._guardian(12, text, network="out"), "Preventive, Basic & Major")

    def test_guardian_service_table_wording(self):
        def page(service, message="", visit=""):
            rows = [(10, [("Service", 10), ("Network", 100), ("Category", 160), ("Coinsurance", 230),
                          ("Message**", 300), ("Last", 600), ("Visit*", 630)]),
                    (30, [(service, 10), ("In-", 100), ("Basic", 160), ("100%", 230),
                          ("\u2022 " + message, 300), (visit, 600)])]
            return [{"text": t, "x0": x, "x1": x + 30, "top": y, "bottom": y + 8}
                    for y, row in rows for t, x in row if t]

        def read(number, *cells):
            return self._guardian(number, "", [page(*cells)])

        self.assertEqual(
            read(42, "Sealants", "Sealant (D1351) is covered on unrestored permanent molars."),
            "unrestored permanent molars",
        )
        self.assertEqual(read(42, "Sealants", "Sealant (D1351) is covered up to age 16."), "No")
        self.assertEqual(
            read(59, "Periodontics", "Submission must include diagnostic pre- operative x-rays "
                 "(not panorex) and periodontal charting."),
            "All 4 Quads - diagnostic preoperative x-rays (not panorex) and periodontal charting",
        )
        self.assertEqual(read(59, "Periodontics", "Other note."), "All 4 Quads")
        for number, service, item in ((65, "Crown/Inlay/Onla", "an inlay, onlay, crown or veneer"),
                                      (71, "Bridge/Denture", "a denture or bridge")):
            note = "Replacement of %s is covered when it is at least 10 years old and is no longer useable."
            self.assertEqual(read(number, service, note % item), "1x10 years")
            other = "Replacement of %s is not covered." % item
            self.assertEqual(read(number, service, other), other)
            self.assertEqual(read(number, service, "Other note."), "No Frequency")
        for number, service in ((91, "Exams/Oral"), (92, "Cleanings/Prophy"), (94, "Fluoride")):
            self.assertEqual(read(number, service, "Note.", "01/01/2026"), "Last DOS 01/01/2026")
            self.assertEqual(read(number, service, "Note.", "Date Not Found"), "No History")
        shared = ("Periodontal maintenance (D4910) is covered under the Basic service category. \u2022 "
                  "Prophylaxis (cleaning) (D1110, D1120) or periodontal maintenance (D4910) is covered "
                  "once in any 6 consecutive month period.")
        self.assertEqual(read(55, "Periodontal Maintenance", shared), "once in any 6 consecutive month period")
        self.assertEqual(read(56, "Periodontal Maintenance", shared), "Yes")
        combined = ("Periodontal maintenance (D4910) is covered once in any 3 consecutive month period. \u2022 "
                    "In addition a combined maximum is applied to periodontal maintenance and "
                    "prophylaxis for a total of 4 in 12 months.")
        self.assertEqual(read(55, "Periodontal Maintenance", combined), "4 in 12 months")
        self.assertEqual(read(56, "Periodontal Maintenance", combined), "Yes")
        separate = "Periodontal maintenance (D4910) is covered once in any 3 consecutive month period."
        self.assertEqual(read(55, "Periodontal Maintenance", separate), "once in any 3 consecutive month period")
        self.assertEqual(read(56, "Periodontal Maintenance", separate), "No")
        group = "Group name Group number Orthodontics age limit\n%s 00401674 19\n%s\u2022 The patient's plan is X.\n"
        self.assertEqual(self._guardian(1, group % ("THERAPY MANAGEMENT", "CORPORATION\n")),
                         "THERAPY MANAGEMENT CORPORATION")
        self.assertEqual(self._guardian(1, group % ("TASKRABBIT, INC.", "")), "TASKRABBIT, INC.")
        # No "Orthodontics age limit" column when the plan has no ortho.
        no_age = "Group name Group number\nACME GLOBAL 00401674\nHOLDINGS LLC\n\u2022 The patient's plan is X.\n"
        self.assertEqual(self._guardian(1, no_age), "ACME GLOBAL HOLDINGS LLC")
        self.assertEqual(self._guardian(2, no_age), "00401674")
        self.assertEqual(self._guardian(2, group % ("TASKRABBIT, INC.", "")), "00401674")
        for network in ("in", "out"):
            rows = [page("Orthodontics", "Not Covered.")]
            # A row without ortho has no network, category or coinsurance.
            rows[0] = [w for w in rows[0] if w["text"] not in ("In-", "Basic", "100%")]
            self.assertEqual(self._guardian(86, "", rows, network), "Not Covered")
            for number in (87, 88, 89, 90):
                self.assertEqual(
                    self._guardian(number, "", network=network,
                                   values={"orthodontics_coverage": "Not Covered"}),
                    "Not Covered", number)
        xrays = "Bitewings: 12/01/2026; FullMouth/ panoramic: Date Not Found"
        self.assertEqual(read(93, "X-Rays", "Note.", xrays), "Last DOS 12/01/2026")
        self.assertEqual(read(95, "X-Rays", "Note.", xrays), "No History")
        self.assertEqual(self._guardian(20, "Missing tooth exclusion applies: Yes"), "Yes")
        self.assertEqual(self._guardian(20, "Missing tooth exclusion applies: No"), "No")
        fluoride = "Fluoride (D1206, D1208) is covered %s subject to all other plan provisions."
        self.assertEqual(read(38, "Fluoride", fluoride % "with no age limit,"), "No Age Limit")
        self.assertEqual(read(38, "Fluoride", fluoride % "up to age 19,"), "0 - 19")
        self.assertEqual(read(38, "Fluoride", "Other note."), "")

    def test_guardian_reads_any_network_name(self):
        # Some plans print their network's name instead of "In network".
        text = (
            "Search coverage by CDT code\n7953 Search\nImplants\n"
            "DG Preferred Major 70% Implant procedures are covered without\n"
            "review, when there is a liability.\nOut-Network Major 60%\nPlan options\n"
            "Deductibles\nIndividual Out of\n$75.00 Yes $75.00\nDental network\n"
            "DG Preferred $50.00 Yes $0.00\nOut of\nFamily Dental 3 per family Yes 2\nnetwork\n"
            "DG Preferred 3 per family Yes 3\nPlan Allowance\n"
            "Dental Out of network $2,500.00 $2,000.00\nDG Preferred $3,000.00 $2,014.00\n"
            "Orthodontic Out of network $1,000.00 $1,000.00 $900.00\n"
            "DG Preferred $2,000.00 $2,000.00 $1,900.00\nMaxRollover summary\nThreshold $1000\n"
        )
        values = {"individual_deductible": "$50.00", "individual_deductible_met": "$0.00"}
        for number, expected in ((6, "$3000.00"), (7, "$2014.00"), (8, "$50.00"), (9, "$0.00"),
                                 (10, "$150.00"), (11, "$150.00"), (52, "70%"),
                                 (88, "$2000.00"), (89, "$1900.00")):
            self.assertEqual(self._guardian(number, text, values=values), expected, number)
        self.assertEqual(self._guardian(6, text, network="out"), "$2500.00")
        self.assertEqual(self._guardian(52, text, network="out"), "60%")
        # Without ortho rows, the rollover amounts are not an ortho maximum.
        no_ortho = re.sub(r"Orthodontic Out.*\nDG Preferred.*\n", "", text)
        self.assertEqual(self._guardian(88, no_ortho), "")
        # No percentage in the code search: a later table is not read instead.
        not_covered = (
            "Search coverage by CDT code\n7953 Search\nImplants\nPlacement of an implant (D6010,\n"
            "D6013) is not covered.\nPlan options\nCleanings In- Preventive 100%\nPreventive 100%\n"
        )
        self.assertEqual(self._guardian(52, not_covered), "Not Covered")

        def page(service, message):
            rows = [(10, [("Service", 10), ("Network", 100), ("Category", 160), ("Coinsurance", 230),
                          ("Message**", 300), ("Last", 600), ("Visit*", 630)]),
                    (30, [(service, 10), ("DG", 100), ("Preventive", 160), ("100%", 230),
                          ("\u2022 " + message, 300), ("11/09/2026", 600)]),
                    (50, [("Preferred", 100)]),
                    (70, [("Preventive", 160), ("80%", 230)])]
            return [{"text": t, "x0": x, "x1": x + 30, "top": y, "bottom": y + 8}
                    for y, row in rows for t, x in row]

        shared = [page("Cleanings/Prophy", "Prophylaxis (cleaning) (D1110, D1120) or periodontal "
                       "maintenance (D4910) is covered twice in any 12 consecutive month period.")]
        self.assertEqual(self._guardian(14, "", shared), "100%")
        self.assertEqual(self._guardian(14, "", shared, "out"), "80%")
        self.assertEqual(self._guardian(92, "", shared), "Last DOS 11/09/2026")
        # The shared frequency can be printed in the Cleanings row only.
        for number in (35, 55):
            self.assertEqual(self._guardian(number, "", shared), "twice in any 12 consecutive month period")
        self.assertEqual(self._guardian(56, "", shared), "Yes")
        fluoride = [page("Fluoride", "Fluoride (D1206) is covered twice in any 12 consecutive month period.")]
        self.assertEqual(self._guardian(37, "", fluoride), "twice in any 12 consecutive month period")
        debridement = [page("Periodontics", "Full mouth debridement (D4355) is covered once per lifetime.")]
        self.assertEqual(self._guardian(63, "", debridement), "once per lifetime")

    def test_guardian_upload_needs_network_status(self):
        import excel_comparison

        self.assertTrue(imagen_row_form.mapped_source_needs_network("guardian"))
        self.assertFalse(imagen_row_form.mapped_source_needs_network("dd_il"))
        client = excel_comparison.app.test_client()
        page = client.get("/imagen-row").get_data(as_text=True)
        self.assertIn('id="pdf-network-warning"', page)
        # PAGE_TEMPLATE is not a raw string; a single "\b" would reach the
        # page as a backspace and the In / Out check would never match.
        self.assertNotIn("\x08", page)
        self.assertIn(r"/\bout(?![a-z])|\boon\b/", page)
        self.assertIn('"guardian"', page.split("networkPdfSources = new Set(", 1)[1].split(")", 1)[0])
        response = client.post(
            "/imagen-row/extract-pdf",
            data={
                "pdf_source": "guardian",
                "patient_name": "Hayes, Sean",
                "pms_payer": "Guardian",
                "provider_network_status": "",
                "pdf": (io.BytesIO(b"%PDF-1.4"), "Hayes, Sean - Guardian.pdf"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(response.status_code, 400)
        self.assertIn("In or Out", response.get_json()["error"])

    # Made-up family in the layout of a DD WI benefits summary.
    DD_WI_TEXT = (
        "Electronic Claims Payer ID: 11111 Sampletown WI 50000\n"
        "Subscriber Name: PAT Q SAMPLE Group Number:123-456\n"
        "Coverage Type: Family Group Name: EXAMPLE CO\n"
        "Satisfied Used Used Used Used Satisfied\n"
        "PAT Q SAMPLE $10.00 $100.50 $.00 $.00 $.00 $.00\n"
        "Start 01/01/2020\n"
        "End / /\n"
        "ROBIN $.00 $1,200.00 $.00 $2,000.00 $.00 $.00\n"
        "SAMPLE\n"
        "Start 02/01/2021\n"
        "End / /\n"
        "FAMILY $30.00 $1,300.50 $.00 $.00 $.00 $.00\n"
        "DEDUCTIBLES &\n"
        "MAXIMUMS\n"
        "Age Limits\n"
        "PAT Q SAMPLE\nBirthdate 03/04/1980\n"
        "ROBIN SAMPLE\nBirthdate 05/06/2012\n"
        "Dependent Orthodontic Age: 25/25\n"
        "Maximums and Deductibles\n"
        "Annual Maximums $1,500.00 $1,400.00 $1,000.00\n"
        "Annual Deductibles $50.00 $50.00 $50.00\n"
        "Ortho Lifetime Maximums $1,500.00 $1,500.00 $1,500.00\n"
        "Annual Family Deductibles None None None\n"
        "(Sample code Benefit Deductible Benefit Deductible Benefit Deductible\n"
        "Preventive(1110) 100% No 90% No 80% No\n"
        "Basic Restor(2140) 80% Yes 70% Yes 60% Yes\n"
        "Antimicrobial(4381) None No None No None No\n"
        "Frequency, Age, and Other Benefit Limitations\n"
        "Is benefit for prosthodontic No, benefit is not available. Ages 16 and up\n"
        "Waiting Listed Below Are Members Who Have Not Satisfied The Waiting Period. Dashes\n"
        "Diagnostic None N/A\n"
        "Major restor 12 months N/A\n"
        "Preventive History - Last Date of Service.\n"
        "PAT Q SAMPLE\n"
        "Exam 01/02/2026 Fluoride 01/03/2024 Full Mouth or Panoramic X-rays 01/04/2025\n"
        "Cleaning 01/05/2026 Bitewing X-rays 01/06/2026\n"
        "ROBIN SAMPLE\n"
        "Exam 02/02/2026 Fluoride Full Mouth or Panoramic X-rays\n"
        "Cleaning 02/05/2026 Bitewing X-rays 02/06/2026\n"
        "Claims\n"
        "ROBIN SAMPLE\n"
    )

    def _dd_wi_read(self, name, dob="", pages=None):
        doc = self._mapped_doc(self.DD_WI_TEXT, pages)
        with mock.patch.object(imagen_row_form, "_MappedDocument", return_value=doc):
            _text, found = imagen_row_form.extract_mapped_fields_from_pdf_bytes(
                b"", imagen_row_form.CARRIER_MAPPINGS["dd_wi"], "",
                {"name": name, "dob": dob},
            )
        return found

    def test_dd_wi_reads_the_patients_own_rows(self):
        pat = self._dd_wi_read("Sample, Pat", "03/04/1980")
        robin = self._dd_wi_read("Robin Sample", "05/06/2012")
        self.assertNotIn("_patient_notice", robin)
        self.assertEqual(pat["effective_date_of_plan"], "01/01/2020")
        self.assertEqual(robin["effective_date_of_plan"], "02/01/2021")
        self.assertEqual(pat["annual_max_remaining"], "$1399.50")
        self.assertEqual(robin["annual_max_remaining"], "$300.00")
        self.assertEqual(pat["individual_deductible_met"], "$40.00")
        self.assertEqual(robin["individual_deductible_met"], "$50.00")
        # Used more than the maximum.
        self.assertEqual(pat["ortho_ltm_remaining"], "$1500.00")
        self.assertEqual(robin["ortho_ltm_remaining"], "$0.00")
        self.assertEqual(robin["family_deductible_met"], "None")
        self.assertEqual(pat["fluoride"], "01/03/2024")
        self.assertEqual(robin["exam"], "02/02/2026")
        self.assertEqual(robin["bitewings"], "02/06/2026")
        self.assertEqual(robin["fluoride"], "No History")
        self.assertEqual(robin["pano_fmx"], "No History")

    def test_dd_wi_max_applies_to_preventative(self):
        def read(text):
            with mock.patch.object(type(self), "DD_WI_TEXT", text):
                return self._dd_wi_read("Pat Sample").get(
                    "preventative_subject_to_annual_max", ""
                )

        text = self.DD_WI_TEXT
        sentence = "sealants are not applied to the individual annual maximum.\n"
        self.assertEqual(read(text), "Yes")
        self.assertEqual(read(text.replace("Waiting Listed", sentence + "Waiting Listed")), "No")
        # Sentence misread, no maximum, or part of the summary missing: empty.
        misread = sentence.replace("individual", "indivdual")
        self.assertEqual(read(text.replace("Waiting Listed", misread + "Waiting Listed")), "")
        self.assertEqual(read(text.replace("Annual Maximums $1,500.00", "Annual Maximums None")), "")
        self.assertEqual(read(text.split("Preventive History")[0]), "")
        self.assertEqual(read(text.replace("Frequency, Age", "x")), "")

    def test_dd_wi_ocr_dash_below_the_heading_top(self):
        # OCR boxes a dash by its ink, lower than the words on its line.
        def row(top, *cells):
            return [
                {"text": text, "x0": x, "x1": x + 20, "top": top + down, "bottom": top + 7}
                for x, text, down in cells
            ]

        def block(top, code, comment):
            words = row(top, (28, code, 0), (56, "-", 3.7), (62, "Exam", 0))
            words += row(top + 20, (30, "Procedure", 0), (87, "Type", 0), (322, "Comments", 0))
            words += row(
                top + 40, (30, code, 0), (76, "Non-Ortho", 0), (120, "100%", 0),
                (174, "90%", 0), (227, "80%", 0), (293, comment, 0),
            )
            return words

        page = block(100, "00120", "2 in a benefit year.") + block(170, "00140", "Applies.")
        found = self._dd_wi_read("Pat Sample", pages=[page])
        self.assertEqual(found["periodic_exams"], "100%")
        self.assertEqual(found["periodic_exams_limitations"], "2 in a benefit year")
        self.assertEqual(found["limited_exams"], "100%")
        self.assertEqual(found["limited_exams_limitations"], "No Frequency")

    def test_dd_wi_pdf_without_text_is_ocrd_on_every_page(self):
        from PIL import Image

        pdf = io.BytesIO()
        pages = [Image.new("RGB", (100, 100), "white") for _ in range(25)]
        pages[0].save(pdf, "PDF", save_all=True, append_images=pages[1:])
        mapping = imagen_row_form.CARRIER_MAPPINGS["dd_wi"]
        words = [{"text": "x", "x0": 0, "x1": 1, "top": 0, "bottom": 1}]
        with mock.patch.object(
            imagen_row_form, "_ocr_image_only_pages_words", return_value=("hello", {24: words})
        ) as ocr, mock.patch.object(imagen_row_form, "_read_pdf_text_and_words") as slow_read:
            doc = imagen_row_form._MappedDocument(
                pdf.getvalue(), ocr=mapping["ocr"], ocr_max_pages=mapping["ocr_max_pages"]
            )
        slow_read.assert_not_called()
        self.assertEqual(ocr.call_args[0][1], [[]] * 25)
        self.assertGreaterEqual(ocr.call_args[0][2], 132)
        self.assertEqual(doc.pages[24], words)
        self.assertEqual(doc.lines[0], "hello")

    def test_map_in_batches_keeps_order(self):
        for workers in (1, 3):
            self.assertEqual(
                list(imagen_row_form._map_in_batches(lambda n: n * 2, iter(range(8)), workers)),
                [n * 2 for n in range(8)],
            )

    def test_dd_wi_unknown_patient_is_left_empty(self):
        for name, dob in (("Alex Sample", "09/09/1999"), ("Robin Other", "05/06/2012"),
                          ("", "")):
            found = self._dd_wi_read(name, dob)
            self.assertIn("_patient_notice", found, name)
            for key in ("effective_date_of_plan", "annual_max_remaining", "ortho_ltm_remaining",
                        "exam", "prophy", "bitewings", "fluoride", "pano_fmx"):
                self.assertNotIn(key, found, name)
            self.assertEqual(found["annual_max_amount"], "$1500.00")

    def test_dd_wi_patient_comes_from_the_file_name(self):
        def name(filename, form_name=""):
            return imagen_row_form.patient_from_upload(filename, form_name, "")["name"]

        self.assertEqual(name("Sample, Robin - DD WI.pdf", "Other, Alex"), "Sample, Robin")
        self.assertEqual(name("Smith-Jones, Ann- DD WI.PDF"), "Smith-Jones, Ann")
        self.assertEqual(name("scan.pdf", "Sample, Robin"), "Sample, Robin")

        # The blank form (no patient link): only the file name says who it is.
        def upload(filename):
            doc = self._mapped_doc(self.DD_WI_TEXT)
            with mock.patch.object(imagen_row_form, "_MappedDocument", return_value=doc):
                return self.client.post(
                    "/imagen-row/extract-pdf",
                    data={"pdf_source": "dd_wi", "pdf": (io.BytesIO(b"%PDF-1.4"), filename)},
                    content_type="multipart/form-data",
                ).get_json()

        payload = upload("Sample, Robin - DD WI.pdf")
        self.assertEqual(payload["patient_notice"], "")
        self.assertEqual(payload["values"]["annual_max_remaining"], "$300.00")
        self.assertEqual(payload["values"]["exam"], "02/02/2026")
        payload = upload("Other, Alex - DD WI.pdf")
        self.assertIn("Other, Alex", payload["patient_notice"])
        self.assertEqual(payload["values"]["exam"], "")

    def test_dd_wi_summary_fields(self):
        found = self._dd_wi_read("Pat Sample")
        self.assertEqual(found["preventative"], "100%")
        self.assertEqual(found["deductible_applies_to"], "Basic Restor")
        self.assertEqual(found["waiting_periods"], "Yes - Major restor")
        self.assertEqual(found["missing_tooth_clause"], "MTC")
        self.assertEqual(found["ortho_age_limits"], "24")
        # Codes that are not in the PDF are left empty, not "Not Covered".
        self.assertNotIn("periodic_exams", found)

    def test_dd_wi_different_dob_fills_with_a_warning(self):
        found = self._dd_wi_read("Sample, Robin", "09/09/1999")
        self.assertEqual(found["exam"], "02/02/2026")
        self.assertIn("DOB", found["_patient_notice"])

    def test_mapped_same_person_last_first_and_first_last(self):
        same = imagen_row_form._mapped_same_person
        for name in ("Sample, Pat", "SAMPLE,PAT", "Sample, Pat Q", "Sample, Pat Quinn", "Sample Pat",
                     "Sample Pat Q", "Pat Sample", "Sample Jr, Pat", "Sample, Pat Jr."):
            self.assertTrue(same(name, "PAT Q SAMPLE"), name)
        for name in ("Sample, Robin", "Pat, Sample", "Sample, Pat R", "Other, Pat", "Sample", ""):
            self.assertFalse(same(name, "PAT Q SAMPLE"), name)
        self.assertTrue(same("De La Cruz, Ana", "ANA M DE LA CRUZ"))
        self.assertTrue(same("Smith-Jones, Ann", "ANN SMITH-JONES"))
        self.assertTrue(same("O'Neil, Sam", "SAM ONEIL"))

    def test_mapped_find_member(self):
        find = imagen_row_form._mapped_find_member
        members = [("PAT Q SAMPLE", "03/04/1980"), ("PAT SAMPLE", "05/06/2012"),
                   ("ROBERTA SAMPLE", "07/08/2014")]
        self.assertEqual(find(members, "Sample, Pat", "05/06/2012"), ("PAT SAMPLE", False))
        self.assertEqual(find(members, "Sample, Pat", ""), ("", False))
        self.assertEqual(find(members, "Sample, Bobbie", "07/08/2014"), ("ROBERTA SAMPLE", False))
        self.assertEqual(find(members, "Sample, Bobbie", ""), ("", False))

    def test_mapped_procedure_rows(self):
        def row(top, *cells):
            return [{"text": t, "x0": x, "x1": x + 5 * len(t), "top": top, "bottom": top + 9}
                    for x, t in cells]

        def text(top, x, line):
            words = []
            for t in line.split():
                words += row(top, (x, t))
                x += 5 * len(t) + 3
            return words

        head = lambda top: text(top, 30, "Procedure Type") + row(top, (380, "Comments"))
        sub = lambda top: row(top, (136, "PPO"), (182, "Premier"))
        percents = ((115, "90%"), (163, "80%"), (212, "70%"))
        page = (
            text(10, 28, "00120 - Evaluation") + head(20) + sub(25)
            + row(37, (30, "00120"), (76, "Non-Ortho90%"), (173, "80%"), (227, "70%"))
            + text(37, 290, "Deductible does not apply. 2 in a benefit year. Age limit is Ages 0-13.")
            + text(60, 28, "02740 - Crown") + head(70) + sub(75)
            + row(87, (76, "Non-")) + text(87, 290, "Deductible does not apply. 5 year intervals. An alternative")
            + row(92, (30, "02740"), *percents)
            + row(97, (76, "Ortho")) + text(97, 290, "allowance may apply.")
            + text(120, 28, "09230 - Nitrous") + head(130) + sub(135)
            + row(147, (30, "09230"), (76, "Ortho"), *percents)
            + text(170, 28, "09230 - Nitrous") + head(180)
            + row(190, (30, "09230"), (76, "Non-Ortho")) + text(190, 135, "Not a Covered Benefit")
            + text(210, 10, "https://example.test/page 5 year intervals")
        )

        def read(part, code, **extra):
            return self._mapped(dict({"type": "procedure", "code": code, "part": part}, **extra), "", [page])

        self.assertEqual(read("percent", "D0120"), "90%")
        self.assertEqual(read("percent", "D0120", index=1), "80%")
        self.assertEqual(read("percent", "D0120", index=2), "70%")
        self.assertEqual(read("frequency", "D0120"), "2 in a benefit year")
        self.assertEqual(read("percent", "D2740"), "90%")
        self.assertEqual(read("frequency", "D2740"), "5 year intervals")
        self.assertEqual(
            read("comment", "D2740"),
            "Deductible does not apply. 5 year intervals. An alternative allowance may apply.",
        )
        self.assertEqual(read("percent", "D9230"), "Not Covered")
        self.assertEqual(read("frequency", "D9230"), "Not Covered")
        self.assertEqual(read("percent", "D9230", prefer="Ortho"), "90%")
        self.assertEqual(read("frequency", "D9230", prefer="Ortho"), "No Frequency")
        self.assertEqual(read("percent", "D9999"), "")
        found = self._dd_wi_read("Pat Sample", pages=[page])
        self.assertEqual(found["periodic_exams"], "90%")
        self.assertEqual(found["crowns_downgrade"], "Yes")
        self.assertEqual(found["nitrous_d9230"], "Not Covered")

    def test_draft_tool_reads_marker_notes(self):
        sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools"))
        import draft_imagen_mapping as draft

        self.assertEqual(draft.marker_entries("F65 & F68"), [([65, 68], "")])
        self.assertEqual(draft.marker_entries("F31- No freq. "), [([31], "No freq.")])
        self.assertEqual(
            draft.marker_entries("F50 - If D7953 is not available = Not Covered.\rF51- No info on web."),
            [([50], "If D7953 is not available = Not Covered."), ([51], "No info on web.")],
        )
        self.assertEqual(draft.note_rule("No freq."), {"type": "fixed", "value": "No Frequency"})
        self.assertEqual(draft.note_rule("No Freq info on web."), {"type": "fixed", "value": "No info on web"})
        self.assertIsNone(draft.note_rule(""))

    PRINCIPAL_TEXT = (
        "Eligibility and Benefits for Member ID: 111222333\n"
        "Employer Number: 7654321 Patient: PAT SAMPLE\n"
        "Employer: EXAMPLE CO LLC Age: 23\n"
        "Member Name: ROBIN SAMPLE Effective Date: 02/01/2024\n"
        "Benefit Period: Calendar Year\n"
        "participating Dentists. Dentists: Call 800-555-0100 to check\n"
        "Missing Tooth Clause A missing tooth clause does not apply.\n"
        "* Orthodontic treatment is covered only for dependent children if the "
        "bands/appliances were placed prior to age 19.\n"
        "Coordination of Benefits are determined by the Standard/Birthday Rule as defined by NAIC.\n"
        "Please mail claims and predeterminations to: Example Life Insurance Company, "
        "PO Box 1, Anytown, IA 50000-0001.\n"
        "Claims may be submitted electronically to: Example Life using Payor ID# 12345.\n"
    )

    @staticmethod
    def _principal_grid(title, deductible, percents, waiting=("None", None, None, None)):
        # None = merged into the cell on the left, as pdfplumber gives it.
        return [
            [title, None, None, None, None],
            ["Benefits as of\n01/02/2026", "Preventive", "Basic", "Major", "* Orthodontia"],
            ["Waiting Period", *waiting],
            [
                "Calendar Year Maximum",
                "Maximum: $1500.00\nRemaining: $900.00\nRollover Amount Remaining: $5.00*",
                None, None, "Lifetime Max:\n$1000.00\nRemaining:\n$400.00",
            ],
            [
                "Calendar Year Individual\nDeductible", "Deductible: $0.00\nRemaining: $0.00",
                f"Deductible: {deductible}\nRemaining: $10.00", None,
                "Deductible: $0.00\nRemaining: $0.00",
            ],
            [
                "Family Deductible", "Deductible: $0.00\nRemaining: $0.00",
                "Deductible: $150.00\nRemaining: $100.00", None,
                "Deductible: $0.00\nRemaining: $0.00",
            ],
            ["Policy Pays", *percents],
        ]

    @staticmethod
    def _principal_block(name, details, history="No History", info=""):
        return [
            [name, "Benefit Plan Details", "History", "Eligibility"],
            [None, details, history, "Eligible"],
            [None, "Additional Information\n" + info, None, None],
        ]

    def _principal_read(self, network="in", tables=None):
        doc = self._mapped_doc(self.PRINCIPAL_TEXT)
        block = self._principal_block
        doc._tables = tables or [
            self._principal_grid("In Network PPO Benefits", "$50.00", ["100%", "80%", "50%", "45%"]),
            self._principal_grid("Out Of Network Benefits", "$75.00", ["90%", "70%", "40%", "35%"]),
            block(
                "Examinations\nD0120, D0150",
                "Unit: Preventive\nFrequency: 2 Examination(s) per calendar\nyear.",
                "01/05/2025\n03/04/2026",
            ),
            block("Limited Oral\nD0140", "Unit: Basic\nFrequency: None", "02/03/2026"),
            block("Full Mouth/Panoramic\nD0210, D0330", "Unit: Preventive\nFrequency: 1 per 36 months"),
            block(
                "Prophylaxis\nD1110, D1120",
                "Unit: Preventive\nFrequency: 2 Cleaning(s) per calendar year. Both apply.",
            ),
            block(
                "Periodontal\nMaintenance\nD4910",
                "Unit: Preventive\nFrequency: 2 Cleaning(s) per calendar year. Both\nroutine cleaning "
                "(D1110/D1120) and periodontal cleaning (D4910) apply towards the 2",
            ),
            block(
                "Sealants\nD1351, D1353", "Unit: Preventive\nFrequency: 1 per 36 months",
                info="Considered only for dependent children under age 16\n"
                "Applicable only to first and second permanent molars.",
            ),
            block(
                "Fillings\nD2140, D2391", "Unit: Basic\nFrequency: 24 month replacement",
                info="Composites are considered at an amalgam rate for posterior teeth",
            ),
            block(
                "Crowns\nD2740", "Unit: Major\nFrequency: 60 months",
                info="Covered services are paid on seat date",
            ),
            [
                ["Extractions\nD7140, D7210", "Benefit Plan Details", "Eligibility"],
                [None, "Unit: Basic", "Eligible"],
            ],
            [["Occlusal Guard\nD9944, D9945", "Not Covered"]],
            [["Non Covered\nD4381, D9230", "Not Covered"],
             [None, "Additional Information\nThis list names D6010 too."]],
        ]
        with mock.patch.object(imagen_row_form, "_MappedDocument", return_value=doc):
            return imagen_row_form.extract_mapped_fields_from_pdf_bytes(
                b"", imagen_row_form.CARRIER_MAPPINGS["principal"], network
            )[1]

    def test_principal_plan_fields(self):
        found = self._principal_read()
        for key, value in {
            "group_name": "EXAMPLE CO LLC", "group_number": "7654321",
            "effective_date_of_plan": "02/01/2024", "calendar_or_fiscal_year": "01/01 - 12/31",
            "annual_max_amount": "$1500.00", "annual_max_remaining": "$900.00",
            "individual_deductible": "$50.00", "individual_deductible_met": "$10.00",
            "family_deductible": "$150.00", "family_deductible_met": "$100.00",
            "deductible_applies_to": "Basic, Major", "preventative_subject_to_annual_max": "Yes",
            "missing_tooth_clause": "No MTC", "waiting_periods": "No",
            "coordination_of_benefits": "Standard/Birthday Rule",
            "orthodontics_coverage": "45%",
            "ortho_age_limits": "Orthodontic treatment is covered only for dependent children "
            "if the bands/appliances were placed prior to age 19",
            "ortho_lifetime_max": "$1000.00", "ortho_ltm_remaining": "$400.00",
            "ortho_deductible": "No Ded", "payer_id": "12345",
            "insurance_mailing_address": "PO Box 1, Anytown, IA 50000-0001",
            "insurance_company_phone": "Example Life Insurance Company / 800-555-0100",
            "_override_pms_subscriber_id": "111222333",
        }.items():
            self.assertEqual(found.get(key), value, key)

    def test_principal_service_blocks(self):
        found = self._principal_read()
        for key, value in {
            "periodic_exams": "100%",
            "periodic_exams_limitations": "2 Examination(s) per calendar year",
            "limited_exams": "80%", "limited_exams_limitations": "No Frequency",
            "fmx_pano_shared_freq": "Yes",
            "prophy_limitations": "2 Cleaning(s) per calendar year",
            "frequency_d4910_d1110": "Yes",
            "age_limit_sealants": "Considered only for dependent children under age 16",
            "perm_molars_only": "Yes",
            "downgrades_posterior_composites": "Yes",
            "crown_d2740": "50%", "crowns_downgrade": "No", "paid_at_prep_or_seat": "Seat Date",
            # No Frequency line in the block.
            "surgical_extraction_d7210": "80%",
            "surgical_extraction_d7210_limitations": "No Frequency",
            "nightguard_d9944": "Not Covered", "nightguard_d9944_limitations": "Not Covered",
            "arestin_d4381": "Not Covered",
            "exam": "03/04/2026, 02/03/2026, 01/05/2025", "prophy": "No History",
        }.items():
            self.assertEqual(found.get(key), value, key)
        # Codes that are not printed in a block's own code list stay empty.
        self.assertNotIn("implant_d6010", found)
        self.assertNotIn("denture_d5110", found)

    def test_principal_out_of_network_uses_the_second_table(self):
        found = self._principal_read("out")
        self.assertEqual(found["individual_deductible"], "$75.00")
        self.assertEqual(found["periodic_exams"], "90%")
        self.assertEqual(found["limited_exams"], "70%")
        self.assertEqual(found["crown_d2740"], "40%")
        self.assertEqual(found["orthodontics_coverage"], "35%")

    def test_principal_waiting_period_per_column(self):
        found = self._principal_read(tables=[self._principal_grid(
            "In Network PPO Benefits", "$0.00", ["100%", "80%", "50%", "50%"],
            waiting=("None", "None", "12 months", "None"),
        )])
        self.assertEqual(found["waiting_periods"], "Yes - Major 12 months")
        self.assertEqual(found["deductible_applies_to"], "None")

    def test_principal_asks_for_the_network_before_the_upload(self):
        response = self.client.post(
            "/imagen-row/extract-pdf",
            data={
                "pdf_source": "principal",
                "pdf": (io.BytesIO(b"%PDF-1.4"), "Sample, Pat - Principal.pdf"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(response.status_code, 400)
        self.assertIn("In or Out", response.get_json()["error"])

    AMERITAS_TEXT = (
        "Benefits as of 01/02/2026\nExample Life Insurance Corp\nThe benefit information\n"
        "P.O. Box 100\ninformation and is subject to\nAnytown, NE 60000-0001\n"
        "1-800-555-0100 / New Claims Fax # 402-555-0101\nElectronic Payer ID 12345\n"
        "Plan Member: SAMPLE,ROBIN\nPlan Number: 0-1234-5\nPlan Sponsor: EXAMPLE CO\n"
        "Effective Date: March 4, 2023\nMissing Teeth: Limited coverage\nfor initial members only.\n"
        "General Plan Information:\n"
        "Benefit Period: calendar year: January 1- December 31\n"
        "Benefit Type/Plan Benefit: Elimination Period:\n"
        "Type 1- Preventive 100% MAB None\nType 2- Basic 80% MAB None\n"
        "Type 3-Major 50% MAB 12 months\nMAB -- Maximum Allowable Benefit.\n"
        "Deductibles: $50 Type 2, Type 3 Annual Combined\n"
        "Family Maximum Deductible: $150 Annual Combined\n"
        "Maximum Annual Benefit: $1,500 Per Individual\n"
        "Orthodontics: There is no orthodontic coverage under this plan.\n"
        "D0120 D0145 Routine Exam Type 1- Preventive 2 per\n"
        "Patient details for SAMPLE,PAT as of 01/02/2026\n"
        "Remaining deductible $20.00\nRemaining maximum $820.50\n"
        "Procedure Next Eligible\nRoutine Exam 1/1/2027\nComprehensive Exam 2/3/2028\n"
        "Bitewings 3/4/2026\nFullmouth 5/6/2029\nProphylaxis (Cleanings) 7/8/2026\n"
        "Fluoride Not Covered\n"
    )

    def _ameritas_page(self):
        cells = [
            (367, 40, "*Please"), (400, 40, "Note:"), (367, 60, "D9999"),
            (46, 100, "Exams"),
            (60, 110, "D0120"), (90, 110, "D0145"), (140, 110, "Routine"), (170, 110, "Exam"),
            (220, 110, "Type"), (238, 110, "1-"), (246, 110, "Preventive"),
            (330, 110, "2"), (338, 110, "per"), (367, 110, "Some"), (395, 110, "note."),
            (325, 122, "benefit"), (328, 134, "period"),
            (60, 150, "D1351"), (140, 150, "Sealant"),
            (220, 150, "Type"), (238, 150, "1"), (244, 150, "-"), (248, 150, "Preventive"),
            (330, 150, "1"), (338, 150, "in"), (346, 150, "3"),
            (367, 150, "To"), (380, 150, "age"), (398, 150, "19."), (415, 150, "Only"),
            (330, 162, "years"), (367, 162, "permanent"), (410, 162, "molars."),
            (46, 180, "Periodontics"),
            (60, 190, "D1110"), (90, 190, "D1120"), (140, 190, "Periodontal"),
            (220, 190, "Type"), (238, 190, "2-Basic"), (330, 190, "2"), (338, 190, "per"),
            (60, 202, "D4346"), (90, 202, "D4910"), (140, 202, "Maintenance"), (328, 202, "year"),
            (46, 220, "Various"), (75, 220, "Procedures"), (150, 220, "Crowns"),
            (220, 220, "Type"), (238, 220, "3-Major"), (330, 220, "No"),
            (367, 220, "Considered"), (420, 220, "at"), (430, 220, "an"),
            (367, 232, "alternate"), (400, 232, "benefit."), (320, 232, "Frequency"),
            (150, 250, "Implants"), (231, 250, "Not"), (248, 250, "Covered"),
        ]
        return [
            {"text": t, "x0": x, "x1": x + 4 * len(t), "top": top, "bottom": top + 8}
            for x, top, t in cells
        ]

    def _ameritas_read(self, source="ameritas", text=None):
        doc = self._mapped_doc(text or self.AMERITAS_TEXT, [self._ameritas_page()])
        with mock.patch.object(imagen_row_form, "_MappedDocument", return_value=doc):
            return imagen_row_form.extract_mapped_fields_from_pdf_bytes(
                b"", imagen_row_form.CARRIER_MAPPINGS[source]
            )[1]

    def test_ameritas_plan_fields(self):
        found = self._ameritas_read()
        for key, value in {
            "group_name": "EXAMPLE CO", "group_number": "0-1234-5",
            "effective_date_of_plan": "03/04/2023", "calendar_or_fiscal_year": "01/01 - 12/31",
            "annual_max_amount": "$1500.00", "annual_max_remaining": "$820.50",
            "individual_deductible": "$50.00", "individual_deductible_met": "$20.00",
            # $150 less the $30 of the individual deductible already used.
            "family_deductible": "$150.00", "family_deductible_met": "$120.00",
            "deductible_applies_to": "Basic, Major",
            "missing_tooth_clause": "Limited coverage for initial members only.",
            "waiting_periods": "Yes - Major 12 months",
            "orthodontics_coverage": "Not Covered", "ortho_lifetime_max": "Not Covered",
            "exam": "Routine Exam - Next Eligible on 01/01/2027, "
                    "Comprehensive Exam - Next Eligible on 02/03/2028",
            "bitewings": "Next Eligible on 03/04/2026", "fluoride": "Not Covered",
            "insurance_mailing_address": "P.O. Box 100, Anytown, NE 60000-0001",
            "payer_id": "12345",
            "insurance_company_phone": "Example Life Insurance Corp / 800-555-0100",
        }.items():
            self.assertEqual(found.get(key), value, key)

    def test_ameritas_service_rows(self):
        found = self._ameritas_read()
        for key, value in {
            "periodic_exams": "100%", "periodic_exams_limitations": "2 per benefit period",
            "sealants_d1351": "100%", "sealants_limitations": "1 in 3 years",
            "age_limit_sealants": "To age 19", "perm_molars_only": "Yes",
            "perio_maint": "80%", "perio_maint_limitations": "2 per year",
            "frequency_d4910_d1110": "Yes",
            "crown_d2740": "50%", "crown_d2740_limitations": "No Frequency",
            "crowns_downgrade": "Yes",
            "implant_d6010": "Not Covered", "implant_d6010_limitations": "Not Covered",
        }.items():
            self.assertEqual(found.get(key), value, key)
        # A service that is not printed stays empty.
        self.assertNotIn("denture_d5110", found)

    def test_ameritas_ortho_details_are_blank_when_ortho_is_covered(self):
        found = self._ameritas_read(text=self.AMERITAS_TEXT.replace(
            "There is no orthodontic coverage under this plan.", "50% to age 19"
        ))
        self.assertEqual(found["orthodontics_coverage"], "50% to age 19")
        self.assertNotIn("ortho_lifetime_max", found)

    def test_reliance_and_standard_share_the_ameritas_mapping(self):
        expected = self._ameritas_read()
        for source, label in (
            ("reliance_standard", "Reliance Standard"), ("standard_insurance", "Standard Insurance"),
        ):
            self.assertEqual(self._ameritas_read(source), expected)
            self.assertIn((source, label), imagen_row_form.PDF_SOURCE_CHOICES)
            self.assertEqual(imagen_row_form.PDF_SOURCE_PAYERS.get(source), label)
            self.assertNotIn("plan_id", imagen_row_form.ev_required_field_keys(source))

    def test_mapping_extends_an_unknown_source_is_skipped(self):
        with tempfile.TemporaryDirectory() as folder:
            for name, body in (
                ("base", '{"source": "base", "payer": "B", "fields": {"F1": {"type": "fixed", "value": "a"}, '
                         '"F2": {"type": "fixed", "value": "b"}}}'),
                ("child", '{"source": "child", "extends": "base", "payer": "C", '
                          '"fields": {"F2": {"type": "fixed", "value": "c"}}}'),
                ("lost", '{"source": "lost", "extends": "nothing"}'),
            ):
                with open(os.path.join(folder, name + ".json"), "w", encoding="utf-8") as handle:
                    handle.write(body)
            mappings = imagen_row_form.load_carrier_mappings(folder)
        self.assertEqual(sorted(mappings), ["base", "child"])
        self.assertEqual(mappings["child"]["payer"], "C")
        self.assertEqual(mappings["child"]["fields"]["F1"]["value"], "a")
        self.assertEqual(mappings["child"]["fields"]["F2"]["value"], "c")
        self.assertEqual(mappings["base"]["fields"]["F2"]["value"], "b")

    UCCI_TEXT = (
        "12/01/2026 12/01/2026 DO120\n"
        "06/02/2026 x3 06/02/2026 po120 F9\n"
        "05/03/2026 05/03/2026 D0140\n"
        "05/03/2026 05/03/2026 D7230 32\n"
        "Service History\n"
        "Payor ID\n"
        "SAMPLE PROGRAM 12 MONTHS Dental Claims\n"
        "11111, 22222, or XX003\n"
        "Member ID 000111222001\n"
        "12/01/2026 12/01/2026 D0120\n"
        "Deductibles\n"
        "No deductible applied to the current\n"
        "Maximums\n"
        "Cost Share\n"
        "$400.00 Applied $1,500.00 Total\n"
        "$1,100.00 Remaining\n"
        "LIFETIME SVC DOLLAR MAX\n"
        "Related Procedures\n"
        "Orthodontics\n"
        "$500.00 Applied $2,000.00Total\n"
        "$1,500.00 Remaining\n"
        "Canceled Enrollment Benefits All Members To Any Age ~ Ortho Related\n"
        "In-Network Group Network Claims Address Payor ID\n"
        "Family Deductible: $150\n"
        "Individual Deductible: $50\n"
        "Individual Maximum: $900 Per Lifetime ~ In network ~ Accident Related\n"
        "Individual Maximum: $2,000 Per Lifetime ~ In network ~ Ortho Related\n"
        "Individual Maximum: $1,500 Per Calendar Year ~ In network\n"
        "Missing Tooth Clause - will not apply\n"
        "Cob Primary Determination | Standard Calculation Method ~ All Claims\n"
        "Seat (cementation/insertion) date should be reported as the Date of Service.\n"
    )

    def _ucci_read(self, text=None, changes=None):
        def row(code, percent, limit, deductible="No", maximum="Yes"):
            return [code, "Name", "Yes", "$10.00", percent, limit, deductible, maximum]

        rows = {
            "D0120": row("D0120", "100%", "In Network | 2 Per\nCalendar Year", maximum="No"),
            "D0210": row("D0210", "100%", "In Network | No\nFrequency Limitation"),
            "D0330": row("D0330", "100%", "In Network | 1 Per 5 Years"),
            "D1110": row("D1110", "100%", "In Network | 3 Per\nCalendar Year ~ In\nCombination With\nPeriodontal Maintenance", maximum="No"),
            "D1120": row("D1120", "80%", "In Network | 3 Per\nCalendar Year", maximum="No"),
            "D1206": row("D1206", "100%", "In Network | 2 Per\nCalendar Year ~ All\nMembers To Any Age"),
            "D1351": row("D1351", "100%", "In Network | 1 Per Tooth\n~ Per 3 Years ~ Under\n19 Years Of Age ~\nPermanent Molars"),
            "D2140": row("D2140", "80%", "In Network | 1 Per 24\nMonths", "Yes"),
            "D2391": row("D2391", "80%", "In Network | 1 Per 24\nMonths | No Alternate\nBenefit"),
            "D2740": row("D2740", "50%", "In Network | Alternate\nBenefit Provision ~ Will\nApply | 1 Per Tooth ~ Per\n5 Years"),
            "D3310": row("D3310", "50%", "In Network"),
            "D4341": row("D4341", "80%", "In Network | 1 Per 24\nMonths"),
            "D4910": row("D4910", "80%", "In Network | 4 Per\nCalendar Year ~ In\nCombination With\nRoutine Cleanings"),
            "D5110": row("D5110", "50%", "In Network | 1 Per 5\nYears | 1 Per 5 Years", "Yes"),
            "D7953": ["D7953", "Bone Graft", "No Coverage", None, None, None, None, None],
            "D8080": row("D8080", "50%", "In Network"),
        }
        rows.update(changes or {})
        doc = self._mapped_doc(self.UCCI_TEXT if text is None else text, [self._ucci_header()])
        doc._tables = [
            [["Wellness Benefits (Additional Benefits)"] + [None] * 7,
             row("D4341", "100%", "All Eligible Medical\nConditions")],
            [["Benefit Details by Procedure"] + [None] * 7]
            + [cells for cells in rows.values() if cells],
        ]
        with mock.patch.object(imagen_row_form, "_MappedDocument", return_value=doc):
            return imagen_row_form.pdf_reader_for_source("ucci")(b"")[1]

    def _ucci_header(self):
        words = []
        for x0, top, text in (
            (29, 90, "Coverage Effective"), (29, 104, "02/03/2020 - PRESENT ACTIVE"),
            (29, 122, "Group / ID"), (29, 136, "SAMPLE COMPANY LONG"), (29, 146, "NAME / 000999"),
            (376, 86, "Claims Address"), (376, 104, "Dental Claims"),
            (376, 120, "P.O. Box 1"), (376, 136, "Sampletown, PA 00000"),
            (494, 40, "Dentist/Practice Name"), (494, 104, "SELECT SOFTWARE"),
            (32, 172, "Deductibles and Maximums"),
        ):
            for word in text.split():
                words.append({"text": word, "x0": x0, "x1": x0 + 5 * len(word), "top": top, "bottom": top + 8})
                x0 += 5 * len(word) + 3
        return words

    def test_ucci_reads_plan_fields(self):
        found = self._ucci_read()
        for key, value in {
            "group_name": "SAMPLE COMPANY LONG NAME", "group_number": "000999",
            "effective_date_of_plan": "02/03/2020", "provider_network_status": "In-Network",
            "calendar_or_fiscal_year": "01/01 - 12/31",
            "annual_max_amount": "$1500.00", "annual_max_remaining": "$1100.00",
            "individual_deductible": "$50.00", "individual_deductible_met": "$50.00",
            "family_deductible": "$150.00", "family_deductible_met": "$150.00",
            "deductible_applies_to": "Basic, Major", "preventative_subject_to_annual_max": "No",
            "missing_tooth_clause": "No MTC", "waiting_periods": "No",
            "coordination_of_benefits": "Standard Calculation Method ~ All Claims",
            "paid_at_prep_or_seat": "Seat Date",
            "ortho_age_limits": "No Age Limit", "ortho_lifetime_max": "$2000.00",
            "ortho_ltm_remaining": "$1500.00", "ortho_deductible": "No Ded",
            "insurance_mailing_address": "P.O. Box 1, Sampletown, PA 00000",
            "payer_id": "11111, 22222, or XX003",
            "_override_pms_subscriber_id": "000111222001",
        }.items():
            self.assertEqual(found.get(key), value, key)

    def test_ucci_reads_code_rows(self):
        found = self._ucci_read()
        for key, value in {
            "preventative": "D1110-100%, D1120-80%", "basic": "80%", "major": "50%",
            # The wellness row of the same code is not used.
            "srp_d4341": "80%", "srp_d4341_limitations": "1 Per 24 Months",
            "quads_allowed_one_day": "All 4 Quads",
            "periodic_exams_limitations": "2 Per Calendar Year",
            "fmx_pano_frequency_limitations": "D0210-No Frequency, D0330-1 Per 5 Years",
            "fmx_pano_shared_freq": "No",
            "prophy_limitations": "3 Per Calendar Year",
            "fluoride_d1206_limitations": "2 Per Calendar Year",
            "age_limit_fluoride": "No Age Limit",
            "sealants_limitations": "1 Per Tooth ~ Per 3 Years",
            "age_limit_sealants": "Under 19 Years Of Age", "perm_molars_only": "Yes",
            "posterior_composite_d2391_limitations": "1 Per 24 Months",
            "downgrades_posterior_composites": "No",
            "crown_d2740_limitations": "1 Per Tooth ~ Per 5 Years", "crowns_downgrade": "Yes",
            "endo_d3310_limitations": "No Frequency",
            "perio_maint_limitations": "4 Per Calendar Year", "frequency_d4910_d1110": "Yes",
            "denture_d5110_limitations": "1 Per 5 Years",
            "bone_graft_d7953": "Not Covered", "bone_graft_d7953_limitations": "Not Covered",
        }.items():
            self.assertEqual(found.get(key), value, key)
        # A code that is not printed stays empty.
        self.assertNotIn("implant_d6010", found)

    def test_ucci_waiting_period_and_missing_srp_row(self):
        crown = ["D2740", "Crown", "Yes", "$1", "50%", "In Network | 12 Months\nWaiting Period | 1 Per 5 Years", "No", "Yes"]
        found = self._ucci_read(changes={"D2740": crown, "D4341": None})
        self.assertEqual(found["waiting_periods"], "Yes - Crowns 12 Months Waiting Period")
        self.assertNotIn("quads_allowed_one_day", found)

    def test_ucci_history_fixes_ocr_codes(self):
        found = self._ucci_read()
        self.assertEqual(found["exam"], "DOS D0120 12/01/2026, 06/02/2026, D0140 05/03/2026")
        self.assertEqual(found["prophy"], "No History")
        # Without the Service History print, "No History" would be a guess.
        self.assertNotIn("prophy", self._ucci_read("12/01/2026 12/01/2026 D0120\n"))

    def test_denticon_waiting_period_note_wordings(self):
        for line, expected in (
            ("Waiting Period Applies to: N/A", "N/A"),
            ("Waiting Period Applies to: Major 12 months", "Major 12 months"),
            ("Waiting Period Applies: Major", "Major"),
            ("Waiting Period Applies: Total 6 months", "Total 6 months"),
        ):
            words = []
            for top, text in ((10, "Benefit Plan Notes"), (30, line)):
                for index, word in enumerate(text.split()):
                    words.append({"text": word, "x0": 20 + index * 60, "x1": 70 + index * 60,
                                  "top": top, "bottom": top + 8})
            self.assertEqual(imagen_row_form._waiting_period_applies_note([words]), expected)

    PYTHON_READ_SOURCES = ("dd_ins", "dd_toolkit", "metlife", "denticon")

    def test_python_read_sources_have_a_mapping_file(self):
        for source in self.PYTHON_READ_SOURCES:
            mapping = imagen_row_form.CARRIER_MAPPINGS[source]
            choices = [key for key, _label in imagen_row_form.PDF_SOURCE_CHOICES]
            self.assertEqual(choices.count(source), 1)
            self.assertEqual(
                dict(imagen_row_form.PDF_SOURCE_CHOICES)[source], mapping["label"]
            )
            self.assertEqual(
                imagen_row_form.PDF_SOURCE_PAYERS.get(source), mapping.get("payer")
            )
            # The page and the server ask for the same EV fields.
            self.assertEqual(
                imagen_row_form.mapped_ev_field_keys(mapping),
                imagen_row_form.ev_required_field_keys(source),
            )
            self.assertFalse(imagen_row_form.mapped_source_needs_network(source))
            for name, rule in mapping["fields"].items():
                self.assertIn(
                    imagen_row_form._mapped_field_number(name),
                    imagen_row_form.IMAGEN_F_FIELD_KEYS,
                    name,
                )
                self.assertEqual(rule["type"], imagen_row_form.MAPPED_READER_RULE, name)
                self.assertTrue(rule["reads"], name)
        self.assertEqual(imagen_row_form.PDF_SOURCE_PAYERS["dd_toolkit"], "DD Toolkit")
        self.assertNotIn("denticon", imagen_row_form.PDF_SOURCE_PAYERS)

    def _read_with_own_rules(self, rules):
        mapping = {
            "source": "metlife",
            "fields": {"F1": {"type": "reader", "reads": "header"}, **rules},
        }
        reader = mock.Mock(
            return_value=("reader text", {"group_name": "Reader", "carrier_phone": "555", "_plan_notes": ["n"]})
        )
        doc = self._mapped_doc("Group Number: 12\n")
        with mock.patch.dict(imagen_row_form.CARRIER_MAPPINGS, {"metlife": mapping}), \
                mock.patch.object(imagen_row_form, "extract_metlife_fields_from_pdf_bytes", reader), \
                mock.patch.object(imagen_row_form, "_MappedDocument", return_value=doc):
            return imagen_row_form.pdf_reader_for_source("metlife")(b"")

    def test_mapping_rule_wins_over_the_python_reader(self):
        text, found = self._read_with_own_rules({
            "F2": {"type": "label", "label": "Group Number"},
            "F4": {"type": "fixed", "value": "PPO"},
        })
        self.assertEqual(text, "reader text")
        self.assertEqual(found["group_number"], "12")
        self.assertEqual(found["provider_network_status"], "PPO")
        # Everything else the reader found is kept.
        self.assertEqual(found["group_name"], "Reader")
        self.assertEqual(found["carrier_phone"], "555")
        self.assertEqual(found["_plan_notes"], ["n"])

    def test_mapping_rule_that_finds_nothing_keeps_the_readers_value(self):
        _text, found = self._read_with_own_rules(
            {"F1": {"type": "label", "label": "Not Printed"}}
        )
        self.assertEqual(found["group_name"], "Reader")

    def test_python_readers_work_without_their_mapping_file(self):
        with mock.patch.object(imagen_row_form, "CARRIER_MAPPINGS", {}):
            self.assertIs(
                imagen_row_form.pdf_reader_for_source("dd_ins"),
                imagen_row_form.extract_dd_ins_fields_from_pdf_bytes,
            )
            self.assertEqual(imagen_row_form.pdf_source_from_form({"pdf_source": "dd_ins"}), "dd_ins")

    def test_mapped_sources_are_registered(self):
        self.assertIn("dd_il", imagen_row_form.CARRIER_MAPPINGS)
        self.assertIn(("dd_il", "DD IL"), imagen_row_form.PDF_SOURCE_CHOICES)
        self.assertEqual(imagen_row_form.PDF_SOURCE_PAYERS.get("dd_il"), "DD IL")
        self.assertEqual(imagen_row_form.pdf_source_from_form({"pdf_source": "dd_il"}), "dd_il")
        self.assertNotIn("plan_id", imagen_row_form.ev_required_field_keys("dd_il"))
        self.assertIn(("guardian", "Guardian"), imagen_row_form.PDF_SOURCE_CHOICES)
        self.assertEqual(imagen_row_form.PDF_SOURCE_PAYERS.get("guardian"), "Guardian")
        self.assertIn(("dd_wi", "DD WI"), imagen_row_form.PDF_SOURCE_CHOICES)
        self.assertEqual(imagen_row_form.PDF_SOURCE_PAYERS.get("dd_wi"), "DD WI")
        self.assertFalse(imagen_row_form.mapped_source_needs_network("dd_wi"))
        self.assertIn(("principal", "Principal"), imagen_row_form.PDF_SOURCE_CHOICES)
        self.assertEqual(imagen_row_form.PDF_SOURCE_PAYERS.get("principal"), "Principal")
        self.assertTrue(imagen_row_form.mapped_source_needs_network("principal"))
        for source in (
            "dd_il", "guardian", "dd_wi", "principal", "ameritas", "reliance_standard",
            "standard_insurance", "ucci",
        ):
            for name, rule in imagen_row_form.CARRIER_MAPPINGS[source]["fields"].items():
                self.assertIn(imagen_row_form._mapped_field_number(name), imagen_row_form.IMAGEN_F_FIELD_KEYS, name)
                self.assertIn(rule["type"], imagen_row_form._MAPPED_RULES, name)

    def test_insurers_that_share_the_dd_il_mapping(self):
        base = imagen_row_form.CARRIER_MAPPINGS["dd_il"]
        page = self.client.get("/imagen-row").get_data(as_text=True)
        for source, label in (("dd_va", "DD VA"), ("dd_co", "DD CO"), ("dd_ks", "DD KS"),
                              ("truassure", "TruAssure")):
            mapping = imagen_row_form.CARRIER_MAPPINGS[source]
            self.assertEqual(mapping["fields"], base["fields"], source)
            self.assertEqual(mapping["ocr"], base["ocr"], source)
            self.assertIn((source, label), imagen_row_form.PDF_SOURCE_CHOICES)
            self.assertEqual(imagen_row_form.PDF_SOURCE_PAYERS[source], label)
            self.assertEqual(imagen_row_form.ev_required_field_keys(source),
                             imagen_row_form.ev_required_field_keys("dd_il"))
            self.assertIn(f'<option value="{source}">{label}</option>', page)

    def test_dd_toolkit_notes_frequency(self):
        freq = imagen_row_form._dd_toolkit_notes_frequency
        self.assertEqual(
            freq(["Posterior composite resin restorations are covered services."]),
            "No Frequency",
        )
        self.assertEqual(freq([]), "No Frequency")
        self.assertEqual(
            freq([
                "Posterior composites are covered.",
                "Fillings are payable once per surface in 24 months.",
            ]),
            "once per surface in 24 months",
        )

    def test_dd_toolkit_missing_tooth_from_last_prosthodontics_note(self):
        text = (
            "Benefit Breakdown\n"
            "Prosthodontics\n"
            "D5110 Denture 60% N/A\n"
            "• Bridgework is limited to once in a five year period.\n"
            "• Payment will be made to replace a tooth that has been missing\n"
            "prior to the effective date of coverage.\n"
            "Implants\n"
            "• Implants are payable once per tooth.\n"
        )
        notes = imagen_row_form._dd_toolkit_section_notes(text, "Prosthodontics")
        self.assertEqual(len(notes), 2)
        self.assertTrue(notes[-1].endswith("effective date of coverage."))
        clause = imagen_row_form._dd_toolkit_missing_tooth_clause
        self.assertEqual(clause(text), "No MTC")
        self.assertEqual(
            clause(text.replace("Payment will be made", "No payment is made")), "MTC"
        )
        self.assertEqual(clause("Benefit Breakdown\nImplants\n"), "")

    def test_dd_toolkit_waiting_period_met_date_column(self):
        text = (
            "Benefit Breakdown\n"
            "Nonparticipating Dentist\n"
            "Diagnostic % Waiting Period Met Date\n"
            "I\n"
            "]D0120 I Oral Exam 100% I NIA\n"
            "Preventive % Waiting Period Met Date\n"
            "DlllO Cleaning 100% 03/01/2027\n"
        )
        met = imagen_row_form._dd_toolkit_table_met_date
        self.assertEqual(met(text, "Diagnostic"), "N/A")
        self.assertEqual(met(text, "Preventive"), "03/01/2027")
        self.assertEqual(met(text, "Implants"), "")

    def test_dd_toolkit_waiting_period_with_two_network_columns(self):
        text = (
            "Benefit Breakdown\n"
            "PPO Dentist Nonparticipating Dentist\n"
            "Waiting Period Waiting Period\n"
            "Diagnostic % Met Date % Met Date\n"
            "D0120 Oral Exam 100% {} 80% 04/01/2027\n"
        )
        met = imagen_row_form._dd_toolkit_table_met_date
        self.assertEqual(met(text.format("N/A")), "N/A")
        self.assertEqual(met(text.format("03/01/2027")), "03/01/2027")

    def test_dd_toolkit_fluoride_frequency_without_age(self):
        strip = imagen_row_form._dd_toolkit_without_age
        for age in ("for age 18 and under", "through age 18", "up to age 18", "under age 19"):
            self.assertEqual(
                strip(f"Fluoride treatments are payable twice per calendar year {age}."),
                "Fluoride treatments are payable twice per calendar year.",
            )
        self.assertEqual(strip("Payable once in 12 months."), "Payable once in 12 months.")

    def test_dd_toolkit_crowns_downgrade(self):
        def downgrade(row, *notes):
            text = f"Benefit Breakdown\nMajor Restorative\nD2740 Crown {row}\n"
            percent = imagen_row_form._dd_toolkit_code_percent(text, "D2740")
            return imagen_row_form._dd_toolkit_crowns_downgrade(text, percent, notes)

        cast = "Cast restorations (including crowns and onlays) are payable once in any five-year period."
        inlay = "Inlays are not covered services and will be optioned to an amalgam or resin restoration."
        self.assertEqual(downgrade("50% N/A 50% N/A", inlay, cast), "No")
        self.assertEqual(downgrade("Optional N/A Optional N/A", cast), "Yes")
        self.assertEqual(downgrade("50% N/A", "Porcelain crowns are optioned to a metal crown."), "Yes")
        self.assertEqual(downgrade("Not Covered N/A", cast), "No")
        self.assertEqual(downgrade("", cast), "")

    def test_dd_toolkit_history_has_no_leading_no(self):
        value = imagen_row_form._dd_toolkit_history_value
        self.assertEqual(
            value("No Payment was issued on service dates of 12/05/2026, 06/13/2026"),
            "Payment was issued on service dates of 12/05/2026, 06/13/2026",
        )
        self.assertEqual(value("No Not covered due to the patient's age"), "Not covered due to the patient's age")
        self.assertEqual(value("Not covered"), "Not covered")
        self.assertEqual(value("Yes"), "Yes")

    def test_dd_toolkit_max_applies_to_reads_the_general_text(self):
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 5 * len(text), "top": top}

        ortho = ((("PPO", 23), ("Dentist", 42), ("Orthodontic", 138), ("on", 206),
                  ("orthodontic", 217), ("services.", 260), ("Lifetime", 507)),
                 (("Premier", 23), ("Dentist", 54)))
        general = ((("General", 138), ("on", 206), ("all", 217), ("services.", 229),
                    ("01/01/2026", 488)), (("Premier", 23), ("Dentist", 54)))
        for order in (ortho + general, general + ortho):
            rows = ((("Maximum", 23), ("Individual", 251)),
                    (("applies", 289), ("to", 317), ("Benefit", 507), ("Periods", 536))) + order
            words = [word(t, x, 20 * i) for i, items in enumerate(rows) for t, x in items]
            self.assertEqual(
                imagen_row_form._dd_toolkit_deductible_applies_to([words], "maximum"),
                "on all services.",
            )

    def test_dd_toolkit_history_without_a_date(self):
        history = imagen_row_form._dd_toolkit_history
        self.assertEqual(history("Yes", None), "No History")
        self.assertEqual(history("No Not covered due to the patient's age", None), "No History")
        self.assertEqual(history("No Payment was issued on service date of 06/13/2026", ["01/01/2020"]),
                         "Payment was issued on service date of 06/13/2026")
        # Office Visit can say only "Yes" while Routine Procedures has the date.
        self.assertEqual(history("Yes", ["05/18/2026"]), "Service date of 05/18/2026")
        self.assertEqual(history(None, None), "")

        def page(*lines):
            return [{"text": t, "x0": 20 + 60 * j, "x1": 70 + 60 * j, "top": 20 * i, "bottom": 20 * i + 8}
                    for i, line in enumerate(lines) for j, t in enumerate(line.split())]

        table = ("Procedures Eligible Service Dates", "Exam Yes", "Full Mouth X-rays Yes 05/18/2026", "Coverages")
        text = "Patient Name: DIANE L MEYER Client/Sub-Client#: 5337-0009"
        dates = imagen_row_form._dd_toolkit_routine_dates
        self.assertEqual(dates([page(*table)], text), {"full mouth x-rays": ["05/18/2026"]})
        self.assertEqual(dates([page("Patient Name: JODY ZELLMANN", *table)], text), {})
        self.assertEqual(dates([page("Patient Name: Diane Meyer", *table)], text),
                         {"full mouth x-rays": ["05/18/2026"]})

    def test_dd_toolkit_ortho_deductible(self):
        ortho = imagen_row_form._dd_toolkit_ortho_deductible
        self.assertEqual(ortho("*** There is no deductible for this contract ***", ""), "No Ded")
        self.assertEqual(ortho("", "The Deductible does not apply to X-rays and orthodontic services."), "No Ded")
        self.assertEqual(ortho("", "on basic and major services."), "No Ded")
        self.assertEqual(ortho("", "on orthodontic services."), "Ded Apply to Ortho")
        self.assertEqual(ortho("", ""), "No Info")

    def test_dd_toolkit_filling_and_crown_notes(self):
        veneer = ("Labial (laminate) veneers are payable if the tooth qualifies for a crown "
                  "for people 12 and older, 1 per 7 years.")
        covered = "Posterior composite resin restorations are covered services."
        filling = imagen_row_form._dd_toolkit_filling_notes
        self.assertEqual(filling([veneer, covered]), [covered])
        self.assertEqual(imagen_row_form._dd_toolkit_notes_frequency(filling([veneer, covered])), "No Frequency")
        crown = imagen_row_form._dd_toolkit_crown_limitation
        cast = "Cast restorations (including crowns and onlays) are payable once in any seven-year period."
        inlay = "Metallic inlays are covered benefits."
        self.assertEqual(crown([cast, inlay]), cast)
        self.assertEqual(crown([inlay, cast]), cast)
        self.assertEqual(crown([inlay]), "No Frequency")

    def test_dd_toolkit_file_is_named_after_the_insurance_company(self):
        name = imagen_row_form.output_pdf_download_name
        values = {"patient_name": "Jane Doe", "pms_payer": "DD Toolkit", "pms_patient_id": "1",
                  "insurance_company_phone": "DD of MI"}
        self.assertEqual(name(values, "bv", "dd_toolkit"), "Jane Doe-Delta Dental MI-1-BV.pdf")
        self.assertEqual(name(values, "ev", "dd_toolkit"), "Jane Doe-Delta Dental MI-1-EV.pdf")
        self.assertEqual(name(values, "bv", "dd_ins"), "Jane Doe-DD Toolkit-1-BV.pdf")
        for typed, payer in (("DD MI", "Delta Dental MI"), ("DD of MI / 800-555-0100", "Delta Dental MI"),
                             ("Delta Dental of Michigan", "Delta Dental Michigan"), ("DD Toolkit", "DD Toolkit")):
            values["insurance_company_phone"] = typed
            self.assertEqual(name(values, "bv", "dd_toolkit"), f"Jane Doe-{payer}-1-BV.pdf")
        # The page saves under the server's name, not one of its own.
        self.assertIn("link.download = blob.fileName;", imagen_row_form.PAGE_TEMPLATE)
        values["insurance_company_phone"] = "www.example.test"
        self.assertEqual(name(values, "bv", "dd_toolkit"), "Jane Doe-DD Toolkit-1-BV.pdf")

    def test_dd_toolkit_cob_payment_option_type(self):
        cob = imagen_row_form._dd_toolkit_cob_payment_option
        text = (
            "Payment Option Type: Wrong\n"
            "COB Information A\nPRINT SECTION\n"
            "Payment Order: Birthday Payment Option Type: Standard\n"
            "Internal COB: Coordination of benefits is NOT allowed\n"
        )
        self.assertEqual(cob(text), "Standard")
        self.assertEqual(
            cob("COB Information\nPayment Option Type: Non-Duplication Internal COB: No"),
            "Non-Duplication",
        )
        self.assertEqual(cob("COB Information\nPayment Order: Birthday"), "")

    def test_dd_toolkit_remaining_is_max_minus_used(self):
        remaining = imagen_row_form._dd_toolkit_remaining
        self.assertEqual(remaining("$90.40", "$1800.00"), "$1709.60")
        self.assertEqual(remaining("$0", "$1,500.00"), "$1500.00")
        self.assertEqual(remaining("$60.00", "$50.00"), "$0.00")
        self.assertEqual(remaining("", "$50.00"), "")

    def test_dd_toolkit_benefit_period(self):
        text = (
            "Eligibility 01/01/2020 to 12/31/2020\n"
            "Maximum and Deductibles\n"
            "Maximum Individual (used/max) Family (used/max)\n"
            "General $ 90.40 I$ 1800.00\n"
            "applies to Benefit Periods\n"
            "on all services, except diagnostic and preventive services\n"
            "Premier Dentist General services. 07/01/2026 to 06/30/2027\n"
            "Orthodontic on orthodontic services. Lifetime\n"
        )
        self.assertEqual(imagen_row_form._dd_toolkit_benefit_period(text), "07/01 - 06/30")
        self.assertEqual(imagen_row_form._dd_toolkit_benefit_period("Maximum and Deductibles"), "")

    def test_dd_toolkit_payor_id_from_client_benefit_information(self):
        text = (
            "Product: Delta Dental PPO Payer ID DDPXX, DDPIN, DDPOH\n"
            "Client Benefit Information A\n"
            "Plan: DDPMI Group Number: 5337\n"
            "Payor ID: DDPMI Group Name: KUKA US Holdings Company LLC\n"
        )
        self.assertEqual(imagen_row_form._dd_toolkit_payor_id(text), "DDPMI")
        self.assertEqual(imagen_row_form._dd_toolkit_payor_id("Payer ID 1"), "")

    def test_dd_toolkit_insurance_company_from_visit_link(self):
        company = imagen_row_form._dd_toolkit_insurance_company
        self.assertEqual(
            company("Internal: No Be sure to visit us at www.deltadentalmi.com to submit"),
            "DD of MI",
        )
        self.assertEqual(company("visit us at http://www.deltadentalmi.com/ to"), "DD of MI")
        self.assertEqual(company("visit us at https://deltadentalks.com"), "DD of KS")
        self.assertEqual(company("visit us at www.deltadentalofnj.com"), "DD of NJ")
        self.assertEqual(company("visit us at www.example.com/ today"), "www.example.com")
        self.assertEqual(company("no link here"), "")

    def test_dd_toolkit_skips_plan_id_for_bv_and_ev(self):
        base = {key: "x" for key in imagen_row_form.EV_FORM_FIELD_KEYS}
        base.update(
            {
                "plan_id": "",
                "patient_name": "Jane Doe",
                "pms_payer": "DD Toolkit",
                "appointment_date": "10/06/2026",
                "effective_date_of_plan": "01/01/2026",
                "date_verified": "11/28/2026",
                "pdf_source": "dd_toolkit",
            }
        )
        self.assertEqual(
            self.client.post("/imagen-row/process", data=base).status_code, 200
        )
        self.assertEqual(
            self.client.post("/imagen-row/process-ev", data=base).status_code, 200
        )

    def test_dd_ins_is_a_pdf_source_with_fixed_payer(self):
        html = self.client.get("/imagen-row").get_data(as_text=True)
        self.assertIn('<option value="dd_ins">DD INS</option>', html)
        self.assertIn('"dd_ins": "DD INS"', html)
        self.assertEqual(
            imagen_row_form.pdf_source_from_form({"pdf_source": "DD_INS"}),
            imagen_row_form.PDF_SOURCE_DD_INS,
        )
        self.assertIs(
            imagen_row_form.pdf_reader_for_source(imagen_row_form.PDF_SOURCE_DD_INS),
            imagen_row_form.extract_dd_ins_fields_from_pdf_bytes,
        )
        self.assertIs(
            imagen_row_form.pdf_reader_for_source(imagen_row_form.PDF_SOURCE_METLIFE),
            imagen_row_form.extract_metlife_fields_from_pdf_bytes,
        )
        self.assertIs(
            imagen_row_form.pdf_reader_for_source(imagen_row_form.PDF_SOURCE_DENTICON),
            imagen_row_form.extract_fields_from_pdf_bytes,
        )
        self.assertEqual(
            imagen_row_form.pms_payer_pdf_notice(
                "DD Michigan", "UCCI INN", imagen_row_form.PDF_SOURCE_DD_INS
            ),
            "",
        )

    def test_dd_ins_member_id_replaces_link_subscriber_id(self):
        ocr_text = (
            "Plan: Delta Dental PPO\n"
            "Member type Date of birth Member ID Group number\n"
            "Subscriber 01/16/1989 115474241401 11291-00036\n"
            "F98 F2\n"
        )
        self.assertEqual(imagen_row_form._dd_ins_member_id(ocr_text), "115474241401")
        self.assertEqual(
            imagen_row_form._dd_ins_member_id("Member ID: W12345678"), "W12345678"
        )
        self.assertEqual(imagen_row_form._dd_ins_member_id("No member table"), "")
        filled, updates = imagen_row_form.fill_missing_fields(
            {"pms_subscriber_id": "LINK-999"},
            {"_override_pms_subscriber_id": "115474241401"},
        )
        self.assertEqual(filled["pms_subscriber_id"], "115474241401")
        self.assertEqual(updates["pms_subscriber_id"], "115474241401")
        # Without a DD INS Member ID the link value stays.
        filled, updates = imagen_row_form.fill_missing_fields(
            {"pms_subscriber_id": "LINK-999"}, {"pms_subscriber_id": "OTHER"}
        )
        self.assertEqual(filled["pms_subscriber_id"], "LINK-999")
        self.assertNotIn("pms_subscriber_id", updates)

    def test_dd_ins_mailing_address_from_claims_section(self):
        text = (
            "Waiting periods\n"
            "Claims mailing address\n"
            "Delta Dental Insurance Company\n"
            "P.O. Box 1809\n"
            "Alpharetta, GA 30023-1809\n"
            "Claim payer ID: 94276\n"
            "This information is based on our records\n"
        )
        self.assertEqual(
            imagen_row_form._dd_ins_mailing_address(text),
            "P.O. Box 1809, Alpharetta, GA 30023-1809",
        )
        with_phone = (
            "Claims mailing address\n"
            "Delta Dental of Kansas\n"
            "PO Box 789769\n"
            "Wichita KS 67278\n"
            "Phone: 800-234-3375\n"
        )
        self.assertEqual(
            imagen_row_form._dd_ins_mailing_address(with_phone),
            "PO Box 789769, Wichita KS 67278",
        )
        phone_same_line = (
            "Claims mailing address\n"
            "Delta Dental\n"
            "123 Main St Topeka 800-234-3375\n"
        )
        self.assertEqual(
            imagen_row_form._dd_ins_mailing_address(phone_same_line),
            "123 Main St Topeka",
        )
        self.assertEqual(imagen_row_form._dd_ins_mailing_address("No section"), "")

    def test_dd_ins_group_name_from_group_line(self):
        ocr_text = (
            "Plan: Delta Dental PPO\n"
            "Group: Roper Technologies, Inc. - Roper Technologies, Inc. F1\n"
            "Member type Date of birth Member ID Group number\n"
        )
        self.assertEqual(
            imagen_row_form._dd_ins_group_name(ocr_text),
            "Roper Technologies, Inc. - Roper Technologies, Inc.",
        )
        self.assertEqual(
            imagen_row_form._dd_ins_group_name("Group: Acme Corp"), "Acme Corp"
        )
        # The "Group number" column header is not the Group line.
        self.assertEqual(
            imagen_row_form._dd_ins_group_name("Member ID Group number"), ""
        )

    def test_dd_ins_group_number_from_member_table(self):
        ocr_text = (
            "Member type Date of birth Member ID Group number\n"
            "Subscriber 01/16/1989 115474241401 11291-00036\n"
            "F98 F2\n"
        )
        self.assertEqual(imagen_row_form._dd_ins_group_number(ocr_text), "11291-00036")
        self.assertEqual(
            imagen_row_form._dd_ins_group_number("Group number: 11291-00036"),
            "11291-00036",
        )
        # A table row without a group column leaves Group Number blank.
        self.assertEqual(
            imagen_row_form._dd_ins_group_number(
                "Member type Date of birth Member ID\nSubscriber 01/16/1989 1154742\n"
            ),
            "",
        )
        self.assertEqual(imagen_row_form._dd_ins_group_number("Group: Acme"), "")

    def test_dd_ins_effective_date_from_member_eligibility(self):
        ocr_text = (
            "Eligibility & Benefits\n\n"
            "Member eligibility\n"
            "07/18/2016 - present\n"
            "F3\n"
        )
        self.assertEqual(
            imagen_row_form._dd_ins_member_eligibility_start(ocr_text), "07/18/2016"
        )
        # Same-row table layout: the date of birth is not a range, so skip it.
        table = (
            "Member type Date of birth Member ID Group number Member eligibility\n"
            "Subscriber 01/16/1989 115474241401 11291-00036 7/1/2020 - 12/31/2026\n"
        )
        self.assertEqual(
            imagen_row_form._dd_ins_member_eligibility_start(table), "07/01/2020"
        )
        self.assertEqual(
            imagen_row_form._dd_ins_member_eligibility_start("Member eligibility\nNone"),
            "",
        )

    def test_dd_ins_cob_from_benefits_overview_first_network(self):
        ocr_text = (
            "Benefits overview\n\n"
            "Eligibility & Benefits\n\n"
            "Select a link from the following list to view specific procedure codes.\n\n"
            "Treatment type Contract benefit level\n\n"
            "F4\n\n"
            "Delta Dental PPO Dentist\n\n"
            "Diagnostic\n"
            "50% - 100%\n"
        )
        self.assertEqual(
            imagen_row_form._dd_ins_benefits_overview_network(ocr_text),
            "Delta Dental PPO Dentist",
        )
        one_line = (
            "Benefits overview\n"
            "Treatment type Contract benefit level\n"
            "F4 Delta Dental PPO Dentist Delta Dental Premier Dentist Non-Delta Dental Dentist\n"
        )
        self.assertEqual(
            imagen_row_form._dd_ins_benefits_overview_network(one_line),
            "Delta Dental PPO Dentist",
        )
        # Provider Network Status uses this value; Coordination of Benefits
        # comes from Plan provisions (COB Rule) instead.
        readers = dict(imagen_row_form._DD_INS_HEADER_READERS)
        self.assertIs(
            readers["provider_network_status"],
            imagen_row_form._dd_ins_benefits_overview_network,
        )
        self.assertNotIn("coordination_of_benefits", readers)
        # --psm 6 OCR lifts the tall Non-Delta header above the PPO column.
        psm6 = (
            "Benefits overview\n"
            "Treatment type Contract benefit level\n"
            "F4 Non-Delta Dental Dentist\n"
            "Delta Dental PPO Dentist Delta Dental Premier Dentist (Benefits based on contract\n"
            "allowance)\n"
            "Diagnostic\n"
            "50% - 100% 50% - 100% 50% - 100%\n"
        )
        self.assertEqual(
            imagen_row_form._dd_ins_benefits_overview_network(psm6),
            "Delta Dental PPO Dentist",
        )
        # Later text pages repeat the table header without the section title.
        self.assertEqual(
            imagen_row_form._dd_ins_benefits_overview_network(
                "Treatment type Contract benefit level\nPreventive\n100% 100% 100%\n"
            ),
            "",
        )

    def test_dd_ins_cob_from_plan_provisions_cob_rule(self):
        # Proportions from the DD INS sample: key column 39, description 170,
        # wrapped lines ~11pt apart (the measured line pitch on that page) and
        # entries ~26pt apart.
        entries = [
            ("Basis of Payment", [
                "PPO Providers are reimbursed at the PPO schedule",
                "and Premier Providers at their Premier schedule.",
                "Costs are higher with a Non-Delta Provider.",
                "This applies in every state.",
            ]),
            ("Orthodontic Payment", [
                "Following the initial claim payment, the remaining",
                "benefit will be paid within 12 months provided",
                "the patient remains eligible and treatment",
                "continues.",
            ]),
            ("Group Internal Dual Coverage", ["N/A"]),
            ("COB Rule", [
                "Standard: Coordination of Benefits (COB) is calculated",
                "(OIC) remaining allowed amount.",
            ]),
            ("Assignment of Benefits", ["Group accepts assignment of benefits."]),
            ("Removal of Impacted Teeth", [
                "If the removal of impacted teeth is covered under your plan,",
                "claims should first be submitted to your dental plan.",
                "Medical plans pay second for these",
                "procedures.",
            ]),
        ]
        lines = [(32, 275, "Plan provisions"), (40, 307, "Provisions"), (170, 307, "Description")]
        top = 307
        for key, description in entries:
            top += 26
            lines.append((39, top, key))
            for offset, value in enumerate(description):
                lines.append((170, top + 11 * offset, value))
            top += 11 * (len(description) - 1)
        # The sample continues with left-aligned tables printed at ~9pt pitch
        # (Waiting periods, Benefit package history).
        top += 40
        lines.append((39, top, "Waiting periods"))
        for row in range(12):
            top += 9
            lines.append((39, top, f"01/01/2026 - PDN0427{row}"))
        page = []
        for line in lines:
            # Small print font: about 3.5pt per character.
            page.extend(_layout_words([line], char_width=3.5))
        self.assertEqual(
            imagen_row_form._metlife_provision_value([page], "cob rule"),
            "Standard: Coordination of Benefits (COB) is calculated "
            "(OIC) remaining allowed amount.",
        )

    def test_dd_ins_calendar_year_from_first_maximums_period(self):
        text = (
            "Maximums\n"
            "Type Treatment type Network Amount Used Remaining\n"
            "Calendar Individual Maximum Diagnostic Delta Dental PPO Dentist $2,500.00\n"
            "Accumulation period for this Endodontics\n"
            "program\n"
            "Adjunctive General Services (Benefits based on contract\n"
            "(1/1/2026 - 12/31/2026)\n"
            "Lifetime Individual Maximum Orthodontics Delta Dental PPO Dentist\n"
            "Deductibles\n"
            "Calendar Family Deductible (7/1/2026 - 6/30/2027)\n"
        )
        self.assertEqual(imagen_row_form._dd_ins_maximums_period(text), "01/01 - 12/31")
        fiscal = "Maximums\nFiscal Individual Maximum\n(7/1/2026 - 6/30/2027)\nDeductibles\n"
        self.assertEqual(imagen_row_form._dd_ins_maximums_period(fiscal), "07/01 - 06/30")
        # A period only under Deductibles is not used.
        self.assertEqual(
            imagen_row_form._dd_ins_maximums_period(
                "Maximums\nLifetime Individual Maximum\nDeductibles\n(1/1/2026 - 12/31/2026)\n"
            ),
            "",
        )
        # Brackets on another Type (Lifetime) are not the calendar row's period.
        self.assertEqual(
            imagen_row_form._dd_ins_maximums_period(
                "Maximums\n(3/1/2026 - 2/28/2027)\n"
                "Calendar Individual Maximum Diagnostic $2,500.00\n"
                "Lifetime Individual Maximum Orthodontics (1/1/2020 - 12/31/2099)\n"
            ),
            "",
        )

    def test_dd_ins_annual_max_from_calendar_individual_maximum(self):
        text = (
            "Maximums\n"
            "Type Treatment type Network Amount Used Remaining\n"
            "Calendar Individual Maximum Diagnostic Delta Dental PPO Dentist "
            "$2,500.00 $109.00 $2,391.00\n"
            "Lifetime Individual Maximum Orthodontics Delta Dental PPO Dentist "
            "$1,500.00 $0.00 $1,500.00\n"
        )
        self.assertEqual(imagen_row_form._dd_ins_individual_maximum(text), "$2,500.00")
        self.assertEqual(
            imagen_row_form._dd_ins_individual_maximum(text, "remaining"), "$2,391.00"
        )
        # Without all three columns, Remaining is left blank (not guessed).
        self.assertEqual(
            imagen_row_form._dd_ins_individual_maximum(
                "Calendar Individual Maximum Diagnostic $2,500.00", "remaining"
            ),
            "",
        )
        # Only the Lifetime (ortho) row: no annual max.
        self.assertEqual(
            imagen_row_form._dd_ins_individual_maximum(
                "Lifetime Individual Maximum Orthodontics $1,500.00 $0.00 $1,500.00"
            ),
            "",
        )
        self.assertEqual(
            imagen_row_form._dd_ins_individual_maximum(
                "Fiscal Individual Maximum Diagnostic\nDelta Dental PPO Dentist $1,000.00"
            ),
            "$1,000.00",
        )

    def test_dd_ins_individual_deductible_amount(self):
        text = (
            "Maximums\n"
            "Calendar Individual Maximum Diagnostic Delta Dental PPO Dentist "
            "$2,500.00 $109.00 $2,391.00\n"
            "Deductibles\n"
            "Calendar Family Deductible Diagnostic Delta Dental PPO Dentist "
            "$150.00 $0.00 $150.00\n"
            "Calendar Individual Deductible Diagnostic Delta Dental PPO Dentist "
            "$50.00 $0.00 $50.00\n"
        )
        self.assertEqual(imagen_row_form._dd_ins_individual_deductible(text), "$50.00")
        remaining = text.replace("$50.00 $0.00 $50.00", "$50.00 $20.00 $30.00")
        self.assertEqual(
            imagen_row_form._dd_ins_individual_deductible(remaining, "remaining"), "$30.00"
        )
        self.assertEqual(
            imagen_row_form._dd_ins_individual_deductible("Calendar Family Deductible $150.00"),
            "",
        )
        self.assertEqual(
            imagen_row_form._dd_ins_period_row_amount(text, "Family Deductible"), "$150.00"
        )
        family_used = text.replace("$150.00 $0.00 $150.00", "$150.00 $40.00 $110.00")
        self.assertEqual(
            imagen_row_form._dd_ins_period_row_amount(
                family_used, "Family Deductible", "remaining"
            ),
            "$110.00",
        )

    def test_dd_ins_deductible_applies_from_family_deductible_treatment_types(self):
        # Positions from the DD INS sample: Type 39, Treatment type 170,
        # Network 290. The list continues on the next page.
        header = [(39, 0, "Type"), (170, 0, "Treatment type"), (290, 0, "Network"),
                  (410, 0, "Amount"), (470, 0, "Used"), (530, 0, "Remaining")]

        def rows(top, items):
            return [(x0, top + dy, text) for x0, dy, text in items]

        page_one = _layout_words(
            [(32, 539, "Deductibles")]
            + rows(642, header)
            + [
                (39, 669, "Calendar Family Deductible"),
                (170, 669, "Diagnostic"),
                (290, 669, "Delta Dental PPO Dentist"),
                (410, 669, "$150.00"), (470, 669, "$0.00"), (530, 669, "$150.00"),
                (39, 683, "Accumulation period for this"),
                (170, 683, "Endodontics"),
                (39, 693, "program"),
                (170, 697, "Adjunctive General Services"),
                (290, 697, "(Benefits based on contract"),
                (39, 703, "(1/1/2026 - 12/31/2026)"),
                (170, 739, "Periodontics"),
                (24, 770, "https://www.deltadentalins.com/provider-tools 2/4"),
            ],
            char_width=4.0,
        )
        page_two = _layout_words(
            [(24, 10, "12/9/26, 8:44 AM Eligibility & Benefits")]
            + rows(40, header)
            + [
                (170, 60, "Prosthodontics; Fixed"),
                (170, 74, "Restorative"),
                (39, 100, "Calendar Individual Deductible"),
                (170, 100, "Diagnostic"),
                (170, 114, "Preventive"),
                (32, 160, "Plan provisions"),
            ],
            char_width=4.0,
        )
        pages = [page_one, page_two]
        self.assertEqual(
            imagen_row_form._dd_ins_treatment_types(pages, "Calendar Family Deductible"),
            "Diagnostic, Endodontics, Adjunctive General Services, Periodontics, "
            "Prosthodontics; Fixed, Restorative",
        )
        self.assertEqual(
            imagen_row_form._dd_ins_treatment_types(pages, "Calendar Individual Deductible"),
            "Diagnostic, Preventive",
        )
        self.assertEqual(
            imagen_row_form._dd_ins_treatment_types(pages, "Fiscal Family Deductible"), ""
        )

    def test_dd_ins_max_applies_to_preventative_from_maximum_treatment_types(self):
        header = [(39, 100, "Type"), (170, 100, "Treatment type"), (290, 100, "Network"),
                  (410, 100, "Amount"), (470, 100, "Used"), (530, 100, "Remaining")]

        def extract(types):
            lines = [(32, 80, "Maximums")] + header
            lines.append((39, 130, "Calendar Individual Maximum"))
            for index, name in enumerate(types):
                lines.append((170, 130 + 14 * index, name))
            lines.append((39, 130 + 14 * len(types) + 20, "Lifetime Individual Maximum"))
            lines.append((170, 130 + 14 * len(types) + 20, "Preventive"))
            words = _layout_words(lines, char_width=4.0)
            with mock.patch.object(
                imagen_row_form, "_read_pdf_text_and_words", return_value=("", words, [words])
            ), mock.patch.object(
                imagen_row_form, "_ocr_image_only_pages_text", return_value=""
            ):
                return imagen_row_form.extract_dd_ins_fields_from_pdf_bytes(b"")[1]

        found = extract(["Diagnostic", "Preventive", "Restorative"])
        self.assertEqual(found["preventative_subject_to_annual_max"], "Yes")
        # Preventive only on the Lifetime row does not count.
        found = extract(["Diagnostic", "Restorative"])
        self.assertEqual(found["preventative_subject_to_annual_max"], "No")

    def test_dd_ins_preventative_from_benefits_overview(self):
        text = (
            "Maximums\n"
            "Calendar Individual Maximum Diagnostic\n"
            "Preventive\n"
            "Restorative\n"
            "12/9/26, 8:44 AM Eligibility & Benefits\n"
            "Treatment type Contract benefit level\n"
            "Preventive\n"
            "100% 100% 100%\n"
            "Routine Cleanings and Fluoride Treatment\n"
            "Restorative\n"
            "50% - 80% 50% - 80% 50% - 80%\n"
        )
        self.assertEqual(imagen_row_form._dd_ins_overview_percent(text, "Preventive"), "100%")
        self.assertEqual(
            imagen_row_form._dd_ins_overview_percent(text, "Restorative"), "50% - 80%"
        )
        # OCR of the page 1 screenshot: marker after the range, no spaces.
        ocr_text = (
            "Treatment type Contract benefit level\n\n"
            "Prosthodontics; Fixed\n"
            "50% -80% F16\n"
            "Inlays, Onlays, Bridges\n\n"
            "Prosthodontics; Removable\n"
            "60% - 90%\n"
        )
        self.assertEqual(
            imagen_row_form._dd_ins_overview_percent(ocr_text, "Prosthodontics"),
            "50% - 80%",
        )
        # --psm 6 OCR: all three columns on one line, marker after the first.
        psm6 = (
            "Treatment type Contract benefit level\n"
            "Endodontics\n"
            "80% F17 80% 80%\n"
            "Root Canals\n"
            "Periodontics\n"
            "70% F18 80% 80%\n"
            "Gum Treatment\n"
            "Oral & Maxillofacial Surgery\n"
            "60% F19 80% 80%\n"
            "Tooth Extraction\n"
        )
        self.assertEqual(
            imagen_row_form._dd_ins_overview_percent(psm6, "Oral & Maxillofacial Surgery"),
            "60%",
        )
        self.assertEqual(imagen_row_form._dd_ins_overview_percent(psm6, "Endodontics"), "80%")
        self.assertEqual(imagen_row_form._dd_ins_overview_percent(psm6, "Periodontics"), "70%")
        # Preventive listed in Maximums only (no overview table): blank.
        self.assertEqual(
            imagen_row_form._dd_ins_overview_percent(
                "Maximums\nPreventive\n$2,500.00\n", "Preventive"
            ),
            "",
        )

    def test_dd_ins_missing_tooth_answer_from_included(self):
        answer = imagen_row_form._dd_ins_included_answer
        self.assertEqual(
            answer("Benefits for prior extractions and missing teeth are included in this plan."),
            "Yes",
        )
        self.assertEqual(answer("Missing teeth are not included in this plan."), "No")
        self.assertEqual(answer("A missing tooth clause applies."), "No")
        self.assertEqual(answer(""), "")

    def test_dd_ins_waiting_periods_answer(self):
        answer = imagen_row_form._dd_ins_waiting_periods_answer
        self.assertEqual(
            answer(
                "Waiting periods\n"
                "No waiting periods exist for the treatments included in the member's "
                "current plan.\n"
                "Benefit package history\n"
            ),
            "Yes",
        )
        self.assertEqual(
            answer("Waiting periods\nMajor services: 12 months\nBenefit package history\n"),
            "No",
        )
        # OCR reads a marker beside the heading as a short word.
        self.assertEqual(
            answer("Waiting periods ree\nNo waiting periods exist for the treatments.\n"), "Yes"
        )
        # "waiting periods" inside a sentence is not the section heading.
        self.assertEqual(answer("Some plans have waiting periods for ortho."), "")

    def test_dd_ins_procedure_percent_from_benefits_search(self):
        # OCR of Benefits search screenshots (sample pages 5, 9, 12).
        ocr_text = (
            "Benefits search\n"
            "D020 €@ doo & vpoiso & vo21I0 & 10330 & = 10220 @\n"
            "Delta Dental PPO Dentist F4\n"
            "F23\n"
            "DO120 100%\n"
            "Contract benefit level percentage covered by Delta Dental U\n"
            "DO140 F25 100%\n"
            "D1351 F39 «= 1OO%\n"
            "D4910 F5480%\n"
            "D5110 F70 50%\n"
        )
        percent = imagen_row_form._dd_ins_procedure_percent
        self.assertEqual(percent(ocr_text, "D0120"), "100%")
        self.assertEqual(percent(ocr_text, "D0140"), "100%")
        self.assertEqual(percent(ocr_text, "D1351"), "100%")
        self.assertEqual(percent(ocr_text, "D4910"), "80%")
        self.assertEqual(percent(ocr_text, "D5110"), "50%")
        self.assertEqual(percent(ocr_text, "D0150"), "")
        # Text-layer pages print D as 0.
        self.assertEqual(percent("00210 100%\nContract benefit level", "D0210"), "100%")
        # A code in a limitation sentence is not a result heading.
        self.assertEqual(percent("either D4910 or D4346 within 80%", "D4346"), "")

    def test_dd_ins_procedure_limitation_column(self):
        # OCR word positions from sample page 5 (D0120 block).
        page = _layout_words(
            [
                (40, 358, "DO120"), (542, 358, "100%"),
                (367, 372, "Contract benefit level percentage covered by Delta Dental"),
                (342, 380, "F91"),
                (40, 391, "Description"), (202, 391, "Limitation"), (257, 391, "D24"),
                (332, 391, "Service date"), (396, 391, "Age limits"), (527, 391, "Pre-approval"),
                (40, 410, "Periodic oral evaluation"), (202, 410, "Benefit is limited to"),
                (275, 410, "F24"),
                (332, 410, "06/09/2026,"), (396, 410, "None"), (527, 410, "None"),
                (40, 419, "patient"), (202, 419, "two of any oral"),
                (332, 419, "12/05/2025,"),
                (202, 430, "a calendar year"), (332, 430, "12/13/2024,"),
                (332, 437, "11/16/2023,"),
                (40, 564, "DO140"), (516, 564, "F25"), (542, 564, "100%"),
                (40, 597, "Description"), (202, 597, "Limitation"), (332, 597, "Service date"),
                (40, 610, "Limited oral evaluation"), (202, 610, "Benefit is limited to two"),
                (332, 610, "None"),
            ],
            char_width=4.0,
        )
        limitation = imagen_row_form._dd_ins_procedure_limitation
        # Search chips at the top of a Benefits search page (sample page 9)
        # name the code before its block; they have no table.
        chips = _layout_words(
            [
                (37, 298, "D1206 od D1208 od D1351 od"),
                (37, 318, "D2950 € 03310 @"),
                (40, 358, "D1206"), (517, 358, "F36"), (542, 358, "100%"),
                (40, 391, "Description"), (202, 391, "Limitation"), (260, 391, "F37"),
                (332, 391, "Service date"), (396, 391, "Age limits"),
                (39, 410, "Topical application"), (202, 410, "Benefit is limited to two"),
                (332, 410, "None"), (396, 410, "Child up to and not including"),
                (202, 419, "procedures within a calendar"), (396, 419, "age 19"),
                (40, 470, "D1208"), (542, 470, "100%"),
            ],
            char_width=4.0,
        )
        self.assertEqual(
            limitation([chips], "D1206"),
            "Benefit is limited to two procedures within a calendar",
        )
        self.assertEqual(
            imagen_row_form._dd_ins_procedure_percent(
                "D1206 od D1208 od D1351 od\nD1206 F36 100%\n", "D1206"
            ),
            "100%",
        )
        # Age limits column; a note typed below it is not the value.
        age_page = chips + _layout_words(
            [(527, 391, "Pre-approval"), (409, 429, "The correct age will be -1 = 18")],
            char_width=4.0,
        )
        self.assertEqual(imagen_row_form._dd_ins_procedure_age_limit([age_page], "D1206"), "18")
        self.assertEqual(
            imagen_row_form._dd_ins_procedure_age_limit([page], "D0120"), "No Age Limit"
        )
        self.assertEqual(
            limitation([page], "D0120"),
            "Benefit is limited to two of any oral a calendar year",
        )
        self.assertEqual(limitation([page], "D0140"), "Benefit is limited to two")
        self.assertEqual(limitation([page], "D0150"), "")
        # Text-layer page (sample page 6): code printed as "00210", and a
        # code inside the Limitation column is limitation text.
        text_page = _layout_words(
            [
                (40, 41, "00210"), (542, 41, "100%"),
                (40, 75, "Description"), (202, 75, "Limitation"), (332, 75, "Service date"),
                (40, 93, "lntraoral"), (202, 93, "Benefit is limited to either one"),
                (332, 93, "02/04/2021,"),
                (40, 102, "radiographic"), (202, 102, "(D0210) intraoral complete"),
                (332, 102, "11/10/2016"),
                (202, 111, "series, or (D0330) panoramic"),
                (202, 120, "radiographic image within a 3"),
                (202, 129, "year period."),
                (40, 165, "00220"), (542, 165, "100%"),
            ],
            char_width=4.0,
        )
        self.assertEqual(
            limitation([text_page], "D0210"),
            "Benefit is limited to either one (D0210) intraoral complete series, "
            "or (D0330) panoramic radiographic image within a 3 year period.",
        )

    def test_dd_ins_codes_value_merges_or_prefixes(self):
        merge = imagen_row_form._dd_ins_codes_value
        self.assertEqual(merge([("D1110", "100%"), ("D1120", "100%")]), "100%")
        self.assertEqual(
            merge([("D1110", "100%"), ("D1120", "80%")]), "D1110-100%, D1120-80%"
        )
        self.assertEqual(merge([("D1110", ""), ("D1120", "80%")]), "80%")
        self.assertEqual(merge([("D1110", ""), ("D1120", "")]), "")
        self.assertEqual(
            merge([("D1110", "Twice a year"), ("D1120", "Once a year")], "; "),
            "D1110-Twice a year; D1120-Once a year",
        )

    def test_dd_ins_prophy_reads_d1110_and_d1120_blocks(self):
        def block(code, top, percent, limitation):
            return [
                (40, 71, top, code), (542, 572, top, percent),
                (40, 79, top + 34, "Description"), (202, 237, top + 34, "Limitation"),
                (332, 358, top + 34, "Service"), (360, 375, top + 34, "date"),
                (396, 409, top + 34, "Age"), (412, 431, top + 34, "limits"),
                (39, 90, top + 52, "Prophylaxis"), (202, 330, top + 52, limitation),
                (332, 350, top + 52, "None"), (396, 410, top + 52, "None"),
            ]

        words = [
            {"text": text, "x0": x0, "x1": x1, "top": top, "bottom": top + 6}
            for x0, x1, top, text in block("01110", 100, "100%", "Twice per year")
            + block("01120", 300, "80%", "Once per year")
        ]
        text = "01110 100%\nContract benefit level\n01120 80%\n"
        percents = [
            (code, imagen_row_form._dd_ins_procedure_percent(text, code))
            for code in ("D1110", "D1120")
        ]
        self.assertEqual(
            imagen_row_form._dd_ins_codes_value(percents), "D1110-100%, D1120-80%"
        )
        limits = [
            (code, imagen_row_form._dd_ins_procedure_limitation([words], code))
            for code in ("D1110", "D1120")
        ]
        self.assertEqual(
            imagen_row_form._dd_ins_codes_value(limits, "; "),
            "D1110-Twice per year; D1120-Once per year",
        )

    def test_dd_ins_covered_answer_from_percentage(self):
        text = "02740 50%\nContract benefit level\n04341 Not covered\n"
        self.assertEqual(imagen_row_form._dd_ins_covered_answer(text, "D2740"), "Covered")
        self.assertEqual(
            imagen_row_form._dd_ins_covered_answer(text, "D4341"), "Not Covered"
        )
        self.assertEqual(imagen_row_form._dd_ins_covered_answer("", "D2740"), "Not Covered")

    def test_dd_ins_quads_allowed_from_d4341_limitation(self):
        quads = imagen_row_form._dd_ins_quads_allowed
        self.assertEqual(
            quads("Limited to 2 quads per day. Limitations apply"),
            "Limited to 2 quads per day",
        )
        self.assertEqual(
            quads(
                "Benefit is limited to once per quadrant within a 24 month period. "
                "Requires radiographs and periodontal charting. Frequency may be "
                "affected by other periodontic services. Limitations apply"
            ),
            "No Limit - Requires radiographs and periodontal charting",
        )
        self.assertEqual(
            quads("Requires charting. Limited to 2 quads per day."),
            "Limited to 2 quads per day - Requires charting",
        )
        # OCR read the full stop before "Requires" as a comma, or lost it.
        for before in ("two calendar years, ", "two calendar years "):
            self.assertEqual(
                quads(f"Benefit is limited to once per quadrant within {before}Requires "
                      "radiographs and periodontal charting. Frequency may be affected."),
                "No Limit - Requires radiographs and periodontal charting",
            )
        # "No Limit" always carries the note, also when the PDF has none.
        note = "No Limit - Requires radiographs and periodontal charting"
        self.assertEqual(quads("No Limitation"), note)
        self.assertEqual(quads(""), note)

    def test_dd_ins_insurance_company_phone(self):
        company_phone = imagen_row_form._dd_ins_insurance_company_phone
        block = (
            "Claims mailing address\nDelta Dental Insurance Company\nP.O. Box 1809\n"
            "Alpharetta, GA 30023-1809\n{phone}Claim payer ID: 94276\n"
        )
        self.assertEqual(
            company_phone(block.format(phone="1-800-521-2651\n")),
            "Delta Dental Insurance Company, 1-800-521-2651",
        )
        self.assertEqual(
            company_phone(block.format(phone="Phone: (800) 521-2651\n")),
            "Delta Dental Insurance Company, (800) 521-2651",
        )
        # No phone above the payer ID line: the ZIP is not read as a phone.
        self.assertEqual(company_phone(block.format(phone="")), "Delta Dental Insurance Company")
        self.assertEqual(company_phone("no section here"), "")

    def test_dd_ins_d4910_combined_d1110(self):
        combined = imagen_row_form._dd_ins_d4910_combined_d1110
        self.assertEqual(
            combined("Benefit is limited to two of either D4910 or D4346 within a calendar year"),
            "No",
        )
        self.assertEqual(
            combined("Limited to two of D4910, D1110 per year"), "Yes"
        )
        self.assertEqual(combined("Twice per year"), "No")
        self.assertEqual(combined(""), "")
        # OCR drops a 1 from the cleaning codes.
        fixed = imagen_row_form._dd_ins_fix_codes("for codes D110, D120, D4346, D4355, and D4910.")
        self.assertEqual(fixed, "for codes D1110, D1120, D4346, D4355, and D4910.")
        self.assertEqual(combined(fixed), "Yes")
        self.assertEqual(imagen_row_form._dd_ins_fix_codes("D120 and D0150"), "D120 and D0150")

    def test_dd_ins_provisions_heading_split_by_ocr(self):
        # OCR puts "Plan" and "provisions" on rows 4pt apart.
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 6 * len(text), "top": top, "bottom": top + 7}

        page = [
            word("Plan", 33, 132), word("provisions", 79, 136.1),
            word("Provisions", 44, 176), word("Description", 220, 176),
            word("Missing", 44, 212), word("Tooth", 81, 212), word("Coverage", 111, 212),
            word("Benefits", 220, 212), word("are", 270, 212), word("included", 292, 212),
            word("in", 220, 225.5), word("this", 240, 225.5), word("plan.", 270, 225.5),
            word("COB", 43, 253), word("Rule", 68, 253), word("Standard:", 220, 253),
            word("lesser", 220, 266.5), word("of", 260, 266.5), word("two.", 280, 266.5),
            word("Assignment", 43, 294), word("of", 110, 294), word("Benefits", 125, 294),
            word("N/A", 220, 294),
            word("https:/Avww.deltadentalins.com/provider-tools", 24, 330),
        ]
        self.assertEqual(
            imagen_row_form._metlife_provision_value([page], "cob rule"),
            "Standard: lesser of two.",
        )
        self.assertEqual(
            imagen_row_form._metlife_provision_value([page], "missing tooth coverage"),
            "Benefits are included in this plan.",
        )

    def test_dd_ins_ocr_reads_pages_with_border_dashes(self):
        pages = [[{"text": "-", "x0": 1, "x1": 2, "top": 1, "bottom": 2}] * 4] * 27
        with mock.patch.object(
            imagen_row_form, "_read_pdf_text_and_words", return_value=("", [], pages)
        ), mock.patch.object(
            imagen_row_form, "_ocr_image_only_pages_words", return_value=("", {})
        ) as ocr:
            imagen_row_form.extract_dd_ins_fields_from_pdf_bytes(b"")
        args, kwargs = ocr.call_args
        self.assertGreaterEqual(args[2], 27)
        self.assertEqual(kwargs.get("max_text_words"), 1)

    def test_dd_ins_overview_percent_on_same_line(self):
        text = (
            "Treatment type Contract benefit level\n"
            "Preventive\n80% - 100% 70% - 100% 70% - 90%\n"
            "Restorative 50% - 80% 50% - 70% 50% - 70%\n"
            "Treatment type Contract benefit level\nRestorative Procedures\n"
        )
        overview = imagen_row_form._dd_ins_overview_percent
        self.assertEqual(overview(text, "Restorative"), "50% - 80%")
        self.assertEqual(overview(text, "Preventive"), "80% - 100%")

    def test_dd_ins_code_answers_blank_when_block_missing(self):
        with mock.patch.object(
            imagen_row_form, "_read_pdf_text_and_words", return_value=("", [], [[]])
        ), mock.patch.object(
            imagen_row_form, "_ocr_image_only_pages_words",
            return_value=("D1206 D1208 D1351 D2140 D2391 D2740\nD1206 100%\n", {}),
        ):
            found = imagen_row_form.extract_dd_ins_fields_from_pdf_bytes(b"")[1]
        for key in (
            "crowns_downgrade", "downgrades_posterior_composites", "arestin_d4381",
            "arestin_d4381_limitations", "quads_allowed_one_day",
        ):
            self.assertNotIn(key, found)
        self.assertEqual(found["paid_at_prep_or_seat"], "Seat Date")

    def test_dd_ins_crowns_downgrade_falls_back_to_d2751(self):
        downgrade = imagen_row_form._dd_ins_crowns_downgrade
        # D2740 present wins, even without a percentage.
        self.assertEqual(downgrade("02740 Not covered\n02751 50%\n"), "Downgrade")
        self.assertEqual(downgrade("02740 50%\n"), "No Downgrade")
        # No D2740: D2751 decides.
        self.assertEqual(downgrade("02751 50%\n"), "No Downgrade")
        self.assertEqual(downgrade("02751 Not covered\n"), "Downgrade")
        # Neither code in the PDF: left blank.
        self.assertEqual(downgrade(""), "")

    def test_dd_ins_fluoride_reads_d1206_and_d1208(self):
        text = "01206 100%\nContract benefit level\n01208 100%\n"
        percents = [
            (code, imagen_row_form._dd_ins_procedure_percent(text, code))
            for code in ("D1206", "D1208")
        ]
        self.assertEqual(imagen_row_form._dd_ins_codes_value(percents), "100%")
        text = "01206 100%\n01208 80%\n"
        percents = [
            (code, imagen_row_form._dd_ins_procedure_percent(text, code))
            for code in ("D1206", "D1208")
        ]
        self.assertEqual(
            imagen_row_form._dd_ins_codes_value(percents), "D1206-100%, D1208-80%"
        )

    def test_dd_ins_perm_molars_reads_tooth_code_column(self):
        words = [
            {"text": text, "x0": x0, "x1": x1, "top": top, "bottom": top + 6}
            for x0, x1, top, text in [
                (40, 71, 571, "D1351"), (542, 572, 571, "100%"),
                (40, 79, 605, "Description"), (160, 195, 605, "Limitation"),
                (280, 300, 605, "Tooth"), (302, 320, 605, "code"),
                (345, 371, 605, "Service"), (373, 388, 605, "date"),
                (420, 433, 605, "Age"), (436, 455, 605, "limits"),
                (39, 64, 623, "Sealant"), (160, 260, 623, "Benefit is limited"),
                (280, 290, 623, "2,"), (292, 302, 623, "3,"), (304, 316, 623, "14,"),
                (345, 363, 623, "None"), (420, 440, 623, "None"),
                (280, 292, 632, "15,"), (294, 306, 632, "18,"),
                (40, 71, 700, "D1352"), (542, 572, 700, "80%"),
            ]
        ]
        self.assertEqual(
            imagen_row_form._dd_ins_procedure_tooth_code([words], "D1351"),
            "2, 3, 14, 15, 18",
        )
        self.assertEqual(
            imagen_row_form._dd_ins_procedure_limitation([words], "D1351"),
            "Benefit is limited",
        )

    def test_dd_ins_tooth_code_from_popup_ocr(self):
        # OCR words from sample page 16: the D1351 pop-up pasted over the page.
        def popup(teeth):
            words = []
            for x0, top, text in [
                (174, 89, "[D155]"),
                (183, 130, "Limitation"), (384, 132, "Age"),
                (480, 131, "Tooth"), (510, 131, "code"),
                (48, 164, "Plan:"), (73, 163, "Delta"),
                (183, 167, "Benefit"), (219, 167, "is"), (384, 167, "Child"),
                (481, 167, teeth[0]), (498, 167, teeth[1]),
                (513, 167, teeth[2]), (528, 167, teeth[3]),
                (183, 180, "within"), (384, 181, "not"), (559, 182, "F42"),
                (183, 194, "without"), (384, 196, "age"), (404, 194, "9"),
                (172, 219, "Current"), (205, 219, "Dental"), (498, 219, "reserved."),
                (40, 393, "D1351"), (716, 450, "100%"),
            ]:
                words.append(
                    {"text": text, "x0": x0, "x1": x0 + 14, "top": top, "bottom": top + 8}
                )
            return words

        first = popup(["03,", "14,", "19,", "30"])
        second = popup(["02,", "15,", "18,", "31"])
        self.assertEqual(
            imagen_row_form._dd_ins_popup_column(first, "tooth", ("code",)),
            "03, 14, 19, 30",
        )
        self.assertEqual(
            imagen_row_form._dd_ins_popup_tooth_code([first, [], first]),
            "03, 14, 19, 30",
        )
        self.assertEqual(
            imagen_row_form._dd_ins_popup_tooth_code([first, second]),
            "03, 14, 19, 30; 02, 15, 18, 31",
        )
        # A normal Benefits search table (no Tooth code header) is not a pop-up.
        table = [
            {"text": t, "x0": x, "x1": x + 30, "top": top, "bottom": top + 8}
            for x, top, t in [
                (43, 495, "Description"), (261, 495, "Limitation"),
                (435, 495, "Service"), (520, 495, "Age"),
                (261, 519, "Benefit"), (436, 519, "None"),
            ]
        ]
        self.assertEqual(imagen_row_form._dd_ins_popup_tooth_code([table]), "")

    def test_dd_ins_sealant_block_skips_typed_note(self):
        # OCR words from sample page 9 (D1351 block). The note row starts
        # left of the Limitation column and runs into it.
        words = []
        for x0, x1, top, text in [
            (40, 71, 571, "D1351"), (533, 539, 571, "«="), (542, 572, 571, "1OO%"),
            (40, 79, 605, "Description"), (202, 237, 605, "Limitation"), (251, 264, 605, "F40"),
            (332, 358, 605, "Service"), (360, 375, 605, "date"), (396, 409, 605, "Age"),
            (412, 431, 605, "limits"), (527, 570, 605, "Pre-approval"),
            (39, 64, 623, "Sealant"), (202, 259, 623, "Benefit is limited"),
            (271, 301, 623, "once per"), (332, 350, 623, "None"),
            (396, 496, 623, "Child up to and not including"),
            (202, 310, 632, "tooth within a 24 month period"), (396, 408, 632, "age"),
            (411, 414, 632, "9"),
            (202, 282, 641, "for teeth without caries"),
            (409, 511, 648, "The correct age will be -1 = 8"),
            (202, 261, 655, "Limitations apply"), (265, 278, 655, "F42"),
            (189, 202, 674, "Th#"), (204, 424, 674, "will be under Limitation - I have attached"),
            (40, 71, 696, "D1351"), (542, 572, 696, "100%"),
        ]:
            words.append({"text": text, "x0": x0, "x1": x1, "top": top, "bottom": top + 6})
        # _layout_words would re-split widths; multi-word cells are fine as one word here.
        self.assertEqual(
            imagen_row_form._dd_ins_procedure_limitation([words], "D1351"),
            "Benefit is limited once per tooth within a 24 month period "
            "for teeth without caries Limitations apply",
        )
        self.assertEqual(imagen_row_form._dd_ins_procedure_age_limit([words], "D1351"), "8")
        self.assertEqual(
            imagen_row_form._dd_ins_procedure_percent("D1351 «= 1OO%\n", "D1351"), "100%"
        )

    def test_dd_ins_procedure_table_continues_on_next_page(self):
        # Sample pages 12-13: D5110 heading at the bottom of page 12, its
        # table at the top of page 13 after the browser print header.
        page_12 = _layout_words(
            [
                (202, 679, "operative period has completed."),
                (40, 716, "D5110"), (509, 716, "F70"), (548, 716, "50%"),
                (371, 731, "Contract benefit level percentage"),
                (24, 770, "https:/Awww.deltadentalins.com/provider-tools 1/2"),
            ],
            char_width=4.0,
        )
        page_13 = _layout_words(
            [
                (25, 17, "12/9/26, 8:46 AM Eligibility & Benefits"),
                (40, 34, "Description"), (202, 34, "Limitation"), (332, 34, "Service date"),
                (396, 34, "Age limits"), (526, 34, "Pre-approval"),
                (39, 52, "Complete denture"), (202, 52, "Benefit is limited to once per"),
                (333, 52, "None"),
                (202, 61, "arch within a 5 year period"),
                (31, 65, "~"),
                (40, 97, "06010"), (548, 97, "50%"),
            ],
            char_width=4.0,
        )
        self.assertEqual(
            imagen_row_form._dd_ins_procedure_limitation([page_12, page_13], "D5110"),
            "Benefit is limited to once per arch within a 5 year period",
        )

    def test_dd_ins_picks_block_for_member_type(self):
        # Sample pages 6-7: two D0274 blocks, one per member group.
        def block(top, count, group):
            return [
                (40, top, "00274"), (542, top, "100%"),
                (40, top + 20, "Description"), (202, top + 20, "Limitation"),
                (332, top + 20, "Service date"),
                (40, top + 38, "Bitewings"), (202, top + 38, f"Benefit is limited to {count}"),
                (202, top + 47, f"caries.For {group}"),
            ]

        page = _layout_words(
            block(100, "two", "Dependents.") + block(200, "one", "Subscriber and Spouse."),
            char_width=4.0,
        )
        limitation = imagen_row_form._dd_ins_procedure_limitation
        self.assertEqual(
            limitation([page], "D0274", "subscriber"),
            "Benefit is limited to one caries.For Subscriber and Spouse.",
        )
        self.assertEqual(
            limitation([page], "D0274", "dependent"),
            "Benefit is limited to two caries.For Dependents.",
        )
        # Unknown member type: first block.
        self.assertEqual(
            limitation([page], "D0274"), "Benefit is limited to two caries.For Dependents."
        )
        self.assertEqual(
            imagen_row_form._dd_ins_member_type(
                "Member type Date of birth Member ID\nSubscriber 01/16/1989 115474241401\n"
            ),
            "subscriber",
        )

    def test_dd_ins_comments_column_table(self):
        # Sample page 15: D9230 has a Description | Comments table, no percent.
        page = _layout_words(
            [
                (40, 248, "09230"),
                (40, 276, "Description"), (202, 276, "Comments"),
                (39, 294, "Administration of nitrous"),
                (202, 294, "This procedure is not a benefit of most"),
                (202, 303, "Delta Dental plans."),
                (40, 330, "09310"), (547, 330, "80%"),
                (40, 365, "Description"), (202, 365, "Limitation"),
            ],
            char_width=4.0,
        )
        self.assertEqual(
            imagen_row_form._dd_ins_procedure_column([page], "D9230", "comments", ""),
            "This procedure is not a benefit of most Delta Dental plans.",
        )
        self.assertEqual(imagen_row_form._dd_ins_procedure_percent("09230\n", "D9230"), "")

    def test_dash_percentage_prints_without_percent_sign(self):
        import pdfplumber

        values = {key: "x" for key in imagen_row_form.ALL_FORM_FIELD_KEYS}
        values.update(
            {
                "nitrous_d9230": "-",
                "bone_graft_d7953": "-",
                "bone_graft_d7953_source": "columns",
                "patient_name": "Jane Doe",
                "pms_payer": "DD INS",
                "appointment_date": "10/06/2026",
            }
        )
        pdf_bytes = imagen_row_form.build_output_pdf_bytes(values, variant="bv")
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            rows = {}
            for page in pdf.pages:
                for word in page.extract_words():
                    rows.setdefault((page.page_number, round(word["top"])), []).append(
                        word["text"]
                    )
        lines = [" ".join(words) for words in rows.values()]
        nitrous = next(line for line in lines if line.startswith("D9230 Nitrous"))
        graft = next(line for line in lines if line.startswith("D7953 Bone Graft"))
        self.assertIn(" - ", nitrous + " ")
        self.assertIn(" - ", graft + " ")
        self.assertNotIn("-%", " ".join(lines))

    def test_dd_ins_procedure_comments(self):
        # OCR words from sample page 14 (D7953 block, no table).
        page = []
        for x0, x1, top, text in [
            (37, 80, 300, "D9944"), (85, 120, 300, "v7953"),
            (40, 77, 456, "D7953"), (493, 506, 456, "F52"),
            (39, 77, 481, "Comments"), (219, 232, 481, "F53"),
            (39, 198, 501, "This procedure code could not be recognized."),
            (40, 80, 537, "D8080"), (548, 572, 537, "50%"),
            (40, 79, 570, "Description"), (202, 237, 570, "Limitation"),
            (40, 90, 588, "Comprehensive"), (202, 260, 588, "Benefit is based"),
        ]:
            page.append({"text": text, "x0": x0, "x1": x1, "top": top, "bottom": top + 6})
        comments = imagen_row_form._dd_ins_procedure_comments
        self.assertEqual(
            comments([page], "D7953"), "This procedure code could not be recognized."
        )
        # A block with a table and no Comments row has no comments.
        self.assertEqual(comments([page], "D8080"), "")
        self.assertEqual(imagen_row_form._dd_ins_procedure_percent("D7953 F52\n", "D7953"), "")

    def test_dd_ins_quads_per_day_from_srp_limitation(self):
        def extract(limitation):
            with mock.patch.object(
                imagen_row_form, "_read_pdf_text_and_words", return_value=("", [], [[]])
            ), mock.patch.object(
                imagen_row_form, "_ocr_image_only_pages_words", return_value=("", {})
            ), mock.patch.object(
                imagen_row_form,
                "_dd_ins_procedure_limitation",
                side_effect=lambda pages, code, member_type="": (
                    limitation if code == "D4341" else ""
                ),
            ):
                return imagen_row_form.extract_dd_ins_fields_from_pdf_bytes(b"")[1]

        found = extract("No Limitation on quadrants per day. Limitations apply")
        self.assertEqual(found["quads_allowed_one_day"], "No Limit - Requires radiographs and periodontal charting")
        found = extract("Benefit is limited to once per quadrant within a 24 month period.")
        self.assertEqual(found["quads_allowed_one_day"], "No Limit - Requires radiographs and periodontal charting")
        self.assertEqual(
            found["srp_d4341_limitations"],
            "Benefit is limited to once per quadrant within a 24 month period.",
        )

    def test_dd_ins_age_limit_wording(self):
        with mock.patch.object(imagen_row_form, "_dd_ins_procedure_column") as column:
            age = imagen_row_form._dd_ins_procedure_age_limit
            for printed, expected in [
                ("Child up to and not including age 19 The correct age will be -1 = 18", "18"),
                ("Child up to and not including agel6", ""),
                ("Child up to age 16", "16"),
                ("None", "No Age Limit"),
                ("Adults only", "Adults only"),
                ("", ""),
            ]:
                column.return_value = printed
                if expected == "":
                    if printed:
                        # OCR glued "age16" ("agel6") is kept as printed.
                        self.assertEqual(age([], "D1351"), printed)
                    else:
                        self.assertEqual(age([], "D1351"), "")
                    continue
                self.assertEqual(age([], "D1206"), expected)

    def test_dd_ins_fix_garbled_codes_in_limitation(self):
        fix = imagen_row_form._dd_ins_fix_codes
        self.assertEqual(
            fix("within a calendar year for codes DlllO, Dll20, D4346, and 04355."),
            "within a calendar year for codes D1110, D1120, D4346, and D4355.",
        )
        self.assertEqual(fix("(D0210) in less than 6 months"), "(D0210) in less than 6 months")
        # Dates, money and percents are left alone.
        self.assertEqual(
            fix("06/09/2026, $2,500.00 and 10000% and 1.01110"),
            "06/09/2026, $2,500.00 and 10000% and 1.01110",
        )

    def test_dd_ins_fmx_pano_shared_from_limitation(self):
        shared = imagen_row_form._dd_ins_fmx_pano_shared
        self.assertEqual(
            shared(
                "Benefit is limited to either one (D0210) intraoral complete series, "
                "or (D0330) panoramic radiographic image within a 3 year period."
            ),
            "Yes",
        )
        self.assertEqual(
            shared("Benefit is limited to one (D0210) intraoral complete series."), "No"
        )
        self.assertEqual(shared(""), "")

    @staticmethod
    def _dd_ins_words(cells):
        return [
            {"text": text, "x0": x0, "x1": x0 + 5 * len(text), "top": top, "bottom": top + height}
            for x0, top, height, text in cells
        ]

    def _dd_ins_utilization_page(self):
        # Layout since December 2026: Utilization sits between Limitation
        # and Service date.
        return self._dd_ins_words([
            (44, 260, 12, "D0330"), (724, 260, 12, "100%"),
            (44, 315, 8, "Description"), (204, 315, 8, "Limitation"),
            (374, 315, 8, "Utilization"), (532, 315, 8, "Service"), (570, 315, 8, "date"),
            (620, 315, 8, "Age"), (643, 315, 8, "limits"), (703, 315, 8, "Pre-approval"),
            (44, 339, 8, "Panoramic"), (204, 339, 8, "Limited"), (245, 339, 8, "to"),
            # "any" has no tall letters, so its box starts lower.
            (260, 342, 8, "any"), (280, 339, 8, "three"),
            (374, 339, 8, "0"), (384, 339, 8, "out"), (402, 339, 8, "of"), (416, 339, 8, "1"),
            (532, 339, 8, "01/02/2025,"), (620, 339, 8, "None"), (703, 339, 8, "None"),
            (204, 351, 8, "D4355,"), (240, 351, 8, "and"), (265, 351, 8, "D4910."),
            (532, 351, 8, "03/04/2020"),
            (204, 363, 8, "View"), (230, 363, 8, "all"), (250, 363, 8, "limitations"),
            (306, 363, 8, "&"), (312, 363, 8, "utiliz"),
            (44, 380, 8, "Limitations"), (99, 380, 8, "apply"), (129, 380, 8, "to:"),
            (204, 380, 8, "D0210,"), (240, 380, 8, "D0330"),
            (204, 420, 8, "Footnote"),
        ])

    def test_dd_ins_utilization_column_is_not_limitation_text(self):
        pages = [self._dd_ins_utilization_page()]
        self.assertEqual(
            imagen_row_form._dd_ins_procedure_limitation(pages, "D0330"),
            "Limited to any three D4355, and D4910.",
        )
        self.assertEqual(
            imagen_row_form._dd_ins_service_history(
                pages, ("D0210", "D0330"), "No History", years=None
            ),
            "DOS D0330 01/02/2025, 03/04/2020",
        )
        self.assertEqual(
            imagen_row_form._dd_ins_procedure_age_limit(pages, "D0330"), "No Age Limit"
        )

    def test_dd_ins_code_inside_limitation_is_not_a_heading(self):
        # The wrapped line "D4355, and D4910." must not take the next table.
        page = self._dd_ins_utilization_page()
        following = [dict(word, top=word["top"] + 300, bottom=word["bottom"] + 300) for word in page]
        self.assertEqual(
            imagen_row_form._dd_ins_procedure_limitation([page + following], "D4355"), ""
        )

    def test_dd_ins_pano_history_reads_d0330(self):
        with mock.patch.object(
            imagen_row_form, "_read_pdf_text_and_words",
            return_value=("D0330 100%\n", [], [self._dd_ins_utilization_page()]),
        ), mock.patch.object(
            imagen_row_form, "_ocr_image_only_pages_words", return_value=("", {})
        ):
            found = imagen_row_form.extract_dd_ins_fields_from_pdf_bytes(b"")[1]
        self.assertEqual(found["pano_fmx"], "DOS D0330 01/02/2025, 03/04/2020")

    def test_dd_ins_tooth_code_from_limitations_and_utilization_popup(self):
        def popup(codes):
            return self._dd_ins_words([
                # The intro sentence also has "limitation" and "applies to".
                (110, 134, 8, "limitation"), (300, 134, 8, "that"), (323, 134, 8, "it"),
                (331, 134, 8, "applies"), (367, 134, 8, "to"),
                (121, 172, 8, "Limitations"), (318, 172, 8, "Applies"), (357, 172, 8, "to"),
                (450, 172, 8, "Utilization"), (587, 172, 8, "Age"),
                (628, 172, 8, "Tooth"), (658, 172, 8, "Code"),
                (121, 207, 8, "Once"), (319, 207, 8, codes[0]), (355, 207, 8, codes[1]),
                (450, 207, 8, "Please"), (587, 207, 8, "No"),
                (628, 207, 8, "02,"), (643, 207, 8, "03,"),
                (628, 221, 8, "14,"), (643, 221, 8, "15"),
                (110, 287, 8, "Current"),
            ])

        tooth_code = imagen_row_form._dd_ins_popup_tooth_code
        self.assertEqual(tooth_code([popup(("D1351,", "D1353"))], "D1351"), "02, 03, 14, 15")
        # Another procedure's pop-up is not used for sealants.
        self.assertEqual(tooth_code([popup(("D2391,", "D2392"))], "D1351"), "")

    def test_dd_ins_heading_code_from_close_ups(self):
        def code(printed, *readings):
            return imagen_row_form._dd_ins_heading_code(printed, lambda n: readings[n])

        self.assertEqual(code("D239)", "D2391", ""), "D2391")
        self.assertEqual(code("D43310", "D3310", "D43310"), "D3310")
        self.assertEqual(code("DO120", "D0120", ""), "D0120")
        # A word that looks like a code changes only when both reads agree.
        self.assertEqual(code("D1551", "D1351", "D1351"), "D1351")
        self.assertEqual(code("D1551", "D1351", "D1851"), "")
        self.assertEqual(code("", "D4381", "D4381"), "D4381")
        self.assertEqual(code("", "D4381", "D438"), "")

    def test_dd_ins_correct_headings_replaces_and_adds(self):
        words = self._dd_ins_words([(44, 40, 12, "D239)"), (724, 40, 12, "100%")])
        text, pages = imagen_row_form._dd_ins_correct_headings(
            "D239) 100%\nComments",
            {3: words},
            {3: [
                ((32, 25, 777, 80), lambda n: "D2391"),
                ((32, 125, 777, 180), lambda n: "D4381"),
            ]},
        )
        self.assertEqual(text, "D2391 100%\nComments\nD4381")
        self.assertEqual([w["text"] for w in pages[3]], ["D2391", "100%", "D4381"])
        self.assertEqual(words[0]["text"], "D239)")

    def test_dd_ins_heading_bands_found_by_color(self):
        from PIL import Image, ImageDraw

        image = Image.new("RGB", (842, 595), "white")
        draw = ImageDraw.Draw(image)
        draw.rectangle((32, 100, 777, 155), fill=(208, 235, 202))
        draw.rectangle((32, 300, 200, 355), fill=(208, 235, 202))  # too narrow
        bands = imagen_row_form._dd_ins_heading_bands(image, 1.0)
        self.assertEqual(len(bands), 1)
        for value, expected in zip(bands[0], (32, 100, 777, 155)):
            self.assertAlmostEqual(value, expected, delta=5)

    def test_dd_ins_ortho_maximum_when_not_first_treatment_type(self):
        text = (
            "Calendar Individual Maximum Diagnostic Delta Dental PPO Dentist "
            "$2,000.00 $100.00 $1,900.00\nRestorative\n"
            "Lifetime Individual Maximum Diagnostic Delta Dental PPO Dentist "
            "$1,500.00 $250.00 $1,250.00\n"
            "Orthodontics Delta Dental Premier Dentist\nDeductibles\n"
        )
        amount = imagen_row_form._dd_ins_ortho_maximum_amount
        self.assertEqual(amount(text, "amount"), "$1,500.00")
        self.assertEqual(amount(text, "remaining"), "$1,250.00")
        self.assertEqual(amount(text.replace("Orthodontics", "Periodontics")), "")

    def test_dd_ins_ortho_lifetime_maximum_row(self):
        text = (
            "Maximums\nType Treatment type Network Amount Used Remaining\n"
            "Calendar Individual Maximum Diagnostic Delta Dental PPO Dentist "
            "$2,500.00 $109.00 $2,391.00\n"
            "Lifetime Individual Maximum Orthodontics Delta Dental PPO Dentist "
            "$1,500.00 $250.00 $1,250.00\n"
        )
        amount = imagen_row_form._dd_ins_ortho_maximum_amount
        self.assertEqual(amount(text, "amount"), "$1,500.00")
        self.assertEqual(amount(text, "remaining"), "$1,250.00")
        self.assertEqual(amount("Calendar Individual Maximum $1.00 $0.00 $1.00"), "")

    def test_dd_ins_service_history_latest_date_per_code(self):
        columns = {
            "D0120": "06/09/2026, 12/05/2025, 12/13/2024",
            "D0140": "None",
            "D0150": "11/10/2016",
            "D1110": "12/05/2025, 06/09/2026",
            "D1120": "None Member eligibility 07/18/2016 present",
            "D1206": "None",
            "D1208": "None",
        }
        with mock.patch.object(
            imagen_row_form,
            "_dd_ins_procedure_column",
            lambda pages, code, header, next_header, member_type="": columns.get(code, ""),
        ):
            def history(codes, years=2):
                return imagen_row_form._dd_ins_service_history(
                    [], codes, "No History", years=years
                )

            # Each code keeps the dates within two years of its own latest
            # date, newest first; "DOS " once at the start.
            self.assertEqual(
                history(("D0120", "D0140", "D0150")),
                "DOS D0120 06/09/2026, 12/05/2025, 12/13/2024, D0150 11/10/2016",
            )
            self.assertEqual(history(("D1110", "D1120")), "DOS D1110 06/09/2026, 12/05/2025")
            self.assertEqual(history(("D1206", "D1208")), "No History")
            self.assertEqual(history(("D0274",)), "")
            # years=None (Pano/FMX) keeps every date.
            self.assertEqual(
                history(("D0120",), years=None),
                "DOS D0120 06/09/2026, 12/05/2025, 12/13/2024",
            )

    def test_dd_ins_procedure_subtext_under_percentage(self):
        text = (
            "D8080 F86 50%\n"
            "Contract benefit level percentage covered by Delta Dental U\n"
            "F90\n"
            "Description Limitation Service date Age limits Pre-approval\n"
        )
        self.assertEqual(
            imagen_row_form._dd_ins_procedure_subtext(text, "D8080"),
            "Contract benefit level percentage covered by Delta Dental",
        )
        self.assertEqual(imagen_row_form._dd_ins_procedure_subtext(text, "D8090"), "")

    def test_dd_ins_payer_id_from_claim_payer_id(self):
        self.assertEqual(
            imagen_row_form._dd_ins_claim_payer_id(
                "Alpharetta, GA 30023-1809\nClaim payer ID: 94276\nThis information"
            ),
            "94276",
        )
        self.assertEqual(
            imagen_row_form._dd_ins_claim_payer_id("Claim Payer ID CDKS1"), "CDKS1"
        )
        self.assertEqual(imagen_row_form._dd_ins_claim_payer_id("Payer: Delta"), "")

    def test_dd_ins_skips_plan_id_for_bv_and_ev(self):
        self.assertNotIn("plan_id", imagen_row_form.DD_INS_EV_FORM_FIELD_KEYS)
        base = {key: "x" for key in imagen_row_form.EV_FORM_FIELD_KEYS}
        base.update(
            {
                "plan_id": "",
                "patient_name": "Jane Doe",
                "pms_payer": "DD INS",
                "appointment_date": "10/06/2026",
                "effective_date_of_plan": "01/01/2026",
                "date_verified": "11/28/2026",
            }
        )
        dd_ins = dict(base, pdf_source="dd_ins")
        self.assertEqual(
            self.client.post("/imagen-row/process", data=dd_ins).status_code, 200
        )
        self.assertEqual(
            self.client.post("/imagen-row/process-ev", data=dd_ins).status_code, 200
        )
        # Denticon still requires Plan ID on the EV output.
        denticon = dict(base, pdf_source="denticon")
        rejected = self.client.post("/imagen-row/process-ev", data=denticon)
        self.assertEqual(rejected.status_code, 400)
        self.assertIn("Plan ID", rejected.get_json()["error"])

    def test_root_without_query_redirects_to_comparison(self):
        response = self.client.get("/")
        self.assertEqual(response.status_code, 302)
        self.assertIn("/comparison", response.headers["Location"])

    def test_root_with_query_prefills_form(self):
        response = self.client.get(
            "/?patient_name=Jane+Doe&patient_dob=01%2F15%2F2010"
            "&subscriber_name=John+Doe&subscriber_dob=03%2F02%2F1980"
            "&pms_subscriber_id=12345&pms_payer=Aetna"
            "&appointment_date=10%2F06%2F2026&provider_name=Dr.+Smith"
            "&location=Main+Office&pms_patient_id=67890"
        )
        self.assertEqual(response.status_code, 200)
        html = response.get_data(as_text=True)
        self.assertIn("Jane Doe", html)
        self.assertIn("01/15/2010", html)
        self.assertIn("John Doe", html)
        self.assertIn("Aetna", html)
        self.assertIn("12345", html)
        self.assertIn("10/06/2026", html)
        self.assertIn("Dr. Smith", html)
        self.assertIn("Main Office", html)
        self.assertIn("Appointment Date", html)
        self.assertIn("Provider Name", html)
        self.assertIn('id="location"', html)
        self.assertIn("67890", html)
        self.assertIn("(PMS) Patient ID", html)
        self.assertIn('id="pdf_source"', html)
        self.assertIn("Other (Denticon)", html)
        self.assertIn(">MetLife<", html)
        self.assertIn('id="pdf" name="pdf" accept="application/pdf,.pdf" disabled', html)
        for _title, section_fields in imagen_row_form.OPTIONAL_FIELD_SECTIONS:
            for _key, label in section_fields:
                self.assertIn(label, html)
        self.assertIn('class="pdf-form"', html)
        self.assertIn('type="date"', html)
        self.assertIn('placeholder="MM/DD/YYYY"', html)
        self.assertIn('id="date_verified"', html)
        self.assertIn('id="date_verified_picker"', html)
        self.assertIn('id="edit-filled-btn"', html)
        self.assertIn("Edit filled fields", html)
        self.assertIn('id="patient_name"', html)
        self.assertIn('id="pms-payer-pdf-note"', html)
        self.assertIn('name="pms_payer_link" value="Aetna"', html)
        self.assertIn('"metlife": "MetLife"', html)
        self.assertIn("payer.value = fixedPayer", html)
        self.assertIn("readonly", html)
        self.assertIn('id="process-btn" disabled', html)
        self.assertIn("Process BV form", html)
        self.assertIn("Processing BV form", html)
        self.assertIn('id="process-ev-btn" disabled', html)
        self.assertIn("Process EV Form", html)
        self.assertIn("Processing EV form", html)
        self.assertRegex(html, r'id="verified_by"[^>]*data-ev-field="1"')
        self.assertRegex(html, r'id="age_limit_sealants"[^>]*data-ev-field="1"')
        self.assertRegex(html, r'id="ortho_age_limits"[^>]*data-ev-field="1"')
        self.assertRegex(html, r'id="ortho_lifetime_max"[^>]*data-ev-field="1"')
        self.assertRegex(html, r'id="ortho_ltm_remaining"[^>]*data-ev-field="1"')
        self.assertNotRegex(html, r'id="perm_molars_only"[^>]*data-ev-field')
        self.assertNotRegex(html, r'id="exam"[^>]*data-ev-field')
        self.assertNotRegex(html, r'id="coordination_of_benefits"[^>]*data-ev-field')
        self.assertNotRegex(html, r'id="deductible_applies_to"[^>]*data-ev-field')
        self.assertNotRegex(html, r'id="missing_tooth_clause"[^>]*data-ev-field')
        self.assertNotRegex(html, r'id="fmx_pano_shared_freq"[^>]*data-ev-field')
        self.assertIn("border: 2px solid #d32f2f", html)
        self.assertIn("border: 2px solid #b8860b", html)
        self.assertIn('id="preview-loader"', html)
        self.assertIn('Filling details…', html)
        self.assertNotIn('Please fill this field.', html)

    def test_form_rows_match_the_bv_pdf(self):
        import pdfplumber

        with pdfplumber.open(io.BytesIO(imagen_row_form.build_output_pdf_bytes({}))) as pdf:
            printed = [
                " ".join(str(row[0] or "").split())
                for page in pdf.pages
                for table in page.extract_tables()
                for row in table
            ]
        on_form = []
        for title, rows in imagen_row_form.FORM_LAYOUT:
            on_form.append(title)
            on_form.extend(row.get("label", "") for row in rows)
        self.assertEqual(on_form, printed)

    def test_every_field_is_on_the_form_once_with_its_requirement(self):
        html = self.client.get("/imagen-row").get_data(as_text=True)
        for key in imagen_row_form.ALL_FORM_FIELD_KEYS:
            self.assertEqual(len(re.findall(r'<input[^>]* id="%s"' % key, html)), 1, key)
            tag = re.search(r'<span class="req-tag (\w+)" data-for="%s">([^<]*)<' % key, html)
            self.assertIsNotNone(tag, key)
            if key in imagen_row_form.EV_FORM_FIELD_KEYS:
                expected = ("ev", "EV required")
            elif key in imagen_row_form.PDF_ONLY_FIELD_KEYS:
                expected = ("none", "Not required")
            else:
                expected = ("bv", "")
            self.assertEqual(tag.groups(), expected, key)

    def test_process_rejects_missing_fields(self):
        response = self.client.post(
            "/imagen-row/process", data={"patient_name": "Jane Doe"}
        )
        self.assertEqual(response.status_code, 400)
        payload = response.get_json()
        self.assertIn("Fill missing fields first", payload["error"])

    def test_process_downloads_pdf(self):
        data = {key: "x" for key in imagen_row_form.FORM_FIELD_KEYS}
        data["patient_name"] = "Jane Doe"
        data["pms_payer"] = "Aetna"
        data["appointment_date"] = "10/06/2026"
        response = self.client.post("/imagen-row/process", data=data)
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.mimetype, "application/pdf")
        self.assertTrue(response.data.startswith(b"%PDF"))
        disposition = response.headers.get("Content-Disposition", "")
        self.assertIn("attachment", disposition)

    def test_history_manual_entries_are_bold(self):
        import pdfplumber

        pdf_bytes = imagen_row_form.build_output_pdf_bytes(
            {
                "patient_name": "Jane Doe",
                "exam": "01/2024",
                "verified_by": "Agent Smith",
                "date_verified": "11/28/2026",
            }
        )

        def font_for(data, needle):
            with pdfplumber.open(io.BytesIO(data)) as pdf:
                chars = [
                    char
                    for page in pdf.pages
                    for char in page.chars
                ]
            ordered = sorted(chars, key=lambda char: (round(char["top"], 1), char["x0"]))
            text = "".join(char["text"] for char in ordered)
            index = text.find(needle)
            self.assertGreaterEqual(index, 0, needle)
            return ordered[index]["fontname"]

        self.assertNotIn("Bold", font_for(pdf_bytes, "01/2024"))
        self.assertIn("Bold", font_for(pdf_bytes, "Agent Smith"))
        self.assertIn("Bold", font_for(pdf_bytes, "11/28/2026"))
        self.assertNotIn("Bold", font_for(pdf_bytes, "Jane Doe"))

        typed = imagen_row_form.build_output_pdf_bytes(
            {
                "exam": "02/2024",
                "_manual_fields": ["exam"],
            }
        )
        self.assertIn("Bold", font_for(typed, "02/2024"))

    def test_typed_fields_are_bold_and_link_fields_stay_regular(self):
        import pdfplumber

        pdf_bytes = imagen_row_form.build_output_pdf_bytes(
            {
                "patient_name": "Jane Doe",
                "patient_dob": "01/15/2010",
                "group_name": "Acme Dental",
                "periodic_exams": "80",
                "pas_d0220_limitations": "Typed note",
                "_manual_fields": [
                    "patient_dob",
                    "group_name",
                    "periodic_exams",
                    "pas_d0220_limitations",
                ],
            }
        )

        def font_for(needle):
            with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
                chars = [char for page in pdf.pages for char in page.chars]
            ordered = sorted(chars, key=lambda char: (round(char["top"], 1), char["x0"]))
            text = "".join(char["text"] for char in ordered)
            index = text.find(needle)
            self.assertGreaterEqual(index, 0, needle)
            return ordered[index]["fontname"]

        self.assertNotIn("Bold", font_for("Jane Doe"))
        self.assertIn("Bold", font_for("01/15/2010"))
        self.assertIn("Bold", font_for("Acme Dental"))
        self.assertIn("Bold", font_for("80%"))
        self.assertIn("Bold", font_for("Typed note"))

        page = self.client.get("/imagen-row")
        html = page.get_data(as_text=True)
        self.assertIn('name="manual_fields"', html)
        self.assertIn("markManual", html)
        response = self.client.post(
            "/imagen-row/process",
            data={
                "patient_name": "Jane Doe",
                "patient_dob": "01/15/2010",
                "subscriber_name": "John Doe",
                "subscriber_dob": "03/02/1980",
                "pms_subscriber_id": "12345",
                "pms_payer": "Aetna",
                "pms_patient_id": "67890",
                "appointment_date": "10/06/2026",
                "provider_name": "Dr Smith",
                "location": "Main",
                "group_name": "Acme Dental",
                "manual_fields": '["group_name"]',
            },
        )
        self.assertEqual(response.status_code, 200)
        with pdfplumber.open(io.BytesIO(response.data)) as pdf:
            chars = [char for page in pdf.pages for char in page.chars]
        ordered = sorted(chars, key=lambda char: (round(char["top"], 1), char["x0"]))
        text = "".join(char["text"] for char in ordered)
        index = text.find("Acme Dental")
        self.assertGreaterEqual(index, 0)
        self.assertIn("Bold", ordered[index]["fontname"])
        name_index = text.find("Jane Doe")
        self.assertNotIn("Bold", ordered[name_index]["fontname"])

    def test_process_ev_downloads_one_page_through_sealant_age_limit(self):
        data = {key: "x" for key in imagen_row_form.EV_FORM_FIELD_KEYS}
        data["patient_name"] = "Jane Doe"
        data["pms_payer"] = "Aetna"
        data["appointment_date"] = "10/06/2026"
        data["effective_date_of_plan"] = "01/01/2026"
        data["verified_by"] = "Agent Smith"
        data["date_verified"] = "11/28/2026"
        data["age_limit_sealants"] = "15"
        response = self.client.post("/imagen-row/process-ev", data=data)
        self.assertEqual(response.status_code, 200)
        self.assertTrue(response.data.startswith(b"%PDF"))
        self.assertIn("Jane Doe-Aetna-x-EV.pdf", response.headers.get("Content-Disposition", ""))
        text, _words, pages = imagen_row_form._read_pdf_text_and_words(response.data)
        self.assertEqual(len(pages), 1)
        self.assertIn("Age Limit on Sealants", text)
        self.assertIn("15", text)
        self.assertLess(text.index("Age Limit on Sealants"), text.index("Orthodontics"))
        self.assertLess(text.index("Orthodontics"), text.index("Age Limits"))
        self.assertLess(text.index("Age Limits"), text.index("Ortho Lifetime Max"))
        self.assertLess(text.index("Ortho Lifetime Max"), text.index("Ortho LTM Remaining"))
        self.assertLess(text.index("Ortho LTM Remaining"), text.index("Verified By"))
        self.assertLess(text.index("Verified By"), text.index("Date Verified"))
        self.assertIn("Agent Smith", text)
        self.assertIn("11/28/2026", text)
        self.assertNotIn("Perm Molars only?", text)
        self.assertNotIn("Ortho Deductible", text)
        self.assertNotIn("History", text)
        self.assertIn("FMX/Pano Frequency", text)
        self.assertNotIn("FMX/Pano Shared freq?", text)
        self.assertNotIn("Coordination of Benefits", text)
        self.assertNotIn("Deductible Applies to:", text)
        self.assertNotIn("Missing Tooth Clause?", text)

    def test_process_ev_rejects_blank_page_fields(self):
        response = self.client.post("/imagen-row/process-ev", data={})
        self.assertEqual(response.status_code, 400)
        payload = response.get_json()
        self.assertIn("Age Limit on Sealants", payload["error"])
        self.assertIn("Age Limits", payload["error"])
        self.assertIn("Ortho Lifetime Max", payload["error"])
        self.assertIn("Ortho LTM Remaining", payload["error"])
        self.assertIn("Verified By", payload["error"])
        self.assertIn("Plan ID", payload["error"])
        filled = {key: "x" for key in imagen_row_form.EV_FORM_FIELD_KEYS}
        filled["plan_id"] = ""
        filled["pdf_source"] = "metlife"
        filled["patient_name"] = "Jane Doe"
        filled["pms_payer"] = "Aetna"
        filled["appointment_date"] = "10/06/2026"
        filled["effective_date_of_plan"] = "01/01/2026"
        filled["date_verified"] = "11/28/2026"
        allowed = self.client.post("/imagen-row/process-ev", data=filled)
        self.assertEqual(allowed.status_code, 200)
        denticon = dict(filled)
        denticon["pdf_source"] = "denticon"
        rejected = self.client.post("/imagen-row/process-ev", data=denticon)
        self.assertEqual(rejected.status_code, 400)
        self.assertIn("Plan ID", rejected.get_json()["error"])

    def test_preview_returns_inline_pdf(self):
        data = {key: "x" for key in imagen_row_form.FORM_FIELD_KEYS}
        data["patient_name"] = "Jane Doe"
        data["pms_payer"] = "Aetna"
        data["appointment_date"] = "10/06/2026"
        response = self.client.post("/imagen-row/preview", data=data)
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.mimetype, "application/pdf")
        self.assertTrue(response.data.startswith(b"%PDF"))
        disposition = response.headers.get("Content-Disposition", "")
        self.assertIn("inline", disposition)

    def test_build_output_pdf_contains_personal_information_table(self):
        pdf_bytes = imagen_row_form.build_output_pdf_bytes(
            {
                "patient_name": "Jane Doe",
                "patient_dob": "01/15/2010",
                "subscriber_name": "John Doe",
                "subscriber_dob": "03/02/1980",
                "pms_subscriber_id": "12345",
                "pms_payer": "Aetna",
                "appointment_date": "10/06/2026",
                "provider_name": "Dr. Smith",
                "location": "Main Office",
                "pms_patient_id": "67890",
                "insurance_mailing_address": "123 Main St",
                "payer_id": "PAYER99",
                "plan_id": "56910",
                "group_name": "Acme Group",
                "provider_network_status": "In Network",
                "coordination_of_benefits": "Primary",
                "effective_date_of_plan": "01/01/2026",
                "annual_max_remaining": "$1200",
                "individual_deductible_met": "$50",
                "family_deductible_met": "$100",
                "preventative_subject_to_annual_max": "No",
                "missing_tooth_clause": "Y",
                "fmx_pano_shared_freq": "Yes",
                "perm_molars_only": "Yes",
                "downgrades_posterior_composites": "No",
                "crowns_downgrade": "To metal",
                "paid_at_prep_or_seat": "Seat",
                "frequency_d4910_d1110": "Combined",
                "quads_allowed_one_day": "2",
                "ortho_ltm_remaining": "$500",
                "exam": "01/2024",
                "prophy": "02/2024",
                "bitewings": "03/2024",
                "fluoride": "04/2024",
                "pano_fmx": "05/2024",
                "verified_by": "Agent Smith",
                "date_verified": "11/28/2026",
                "periodic_exams": "100",
                "fluoride_d1206": "0",
                "preventative": "0",
                "basic": "80",
                "age_limit_fluoride": "19",
            }
        )
        text = imagen_row_form.extract_text_from_pdf_bytes(pdf_bytes)
        self.assertIn("Personal Information", text)
        self.assertIn("Location Name/ Doctor Name", text)
        self.assertIn("Main Office/ Dr. Smith", text)
        self.assertIn("Appointment Date", text)
        self.assertIn("10/06/2026", text)
        self.assertLess(
            text.index("Location Name/ Doctor Name"),
            text.index("Patient name, DOB"),
        )
        self.assertLess(text.index("Appointment Date"), text.index("Patient name, DOB"))
        self.assertIn("Patient name, DOB", text)
        self.assertIn("Jane Doe", text)
        self.assertIn("01/15/2010", text)
        self.assertIn("Subscriber ID #", text)
        self.assertIn("Patient ID #", text)
        self.assertIn("67890", text)
        self.assertIn("Insurance Company/Phone #", text)
        self.assertIn("Aetna", text)
        self.assertIn("Insurance Mailing Address", text)
        self.assertIn("123 Main St", text)
        self.assertIn("Payer ID #", text)
        self.assertIn("PAYER99", text)
        self.assertIn("Plan ID", text)
        self.assertIn("56910", text)
        self.assertLess(text.index("Plan ID"), text.index("Group Number"))
        self.assertIn("Group Name", text)
        self.assertIn("Acme Group", text)
        self.assertIn("Group Number", text)
        self.assertIn("Provider Network Status", text)
        self.assertIn("In Network", text)
        self.assertIn("Coordination of Benefits", text)
        self.assertIn("Primary", text)
        self.assertIn("Benefit Breakdown", text)
        self.assertIn("Effective Date of Plan", text)
        self.assertIn("01/01/2026", text)
        self.assertIn("Calendar or Fiscal Year", text)
        self.assertIn("Annual Max Amount", text)
        self.assertIn("Annual Max Remaining", text)
        self.assertIn("$1200", text)
        self.assertIn("Individual Deductible", text)
        self.assertIn("Individual Deductible Remaining", text)
        self.assertIn("$50", text)
        self.assertIn("Family Deductible", text)
        self.assertIn("Family Deductible Remaining", text)
        self.assertIn("$100", text)
        self.assertIn("Deductible Applies to:", text)
        self.assertIn("Prev/Basic/Major/Ortho", text)
        self.assertIn("Does Max Apply to Preventative", text)
        self.assertIn("Coverage Percentage", text)
        self.assertIn("Limitations", text)
        self.assertIn("Preventative", text)
        self.assertIn("Basic", text)
        self.assertIn("Major", text)
        self.assertIn("Endo", text)
        self.assertIn("Perio", text)
        self.assertIn("Oral Surgery", text)
        self.assertIn("Missing Tooth Clause?", text)
        self.assertIn("Waiting Periods?", text)
        self.assertIn("Frequencies, Coverage", text)
        self.assertIn("Percentage", text)
        self.assertIn("Limitations", text)
        self.assertIn("Periodic Exams (D0120)", text)
        self.assertIn("Limited Exams (D0140)", text)
        self.assertIn("FMX/Pano Frequency", text)
        self.assertIn("D0210/D0330", text)
        self.assertIn("FMX/Pano Shared freq?", text)
        self.assertIn("D0220: PAs", text)
        self.assertIn("Bitewings (D0274)", text)
        self.assertIn("Prophy (D1120 or D1110)", text)
        self.assertIn("Fluoride (D1206)", text)
        self.assertIn("100%", text)
        self.assertEqual(text.count("Not Covered"), 2)
        self.assertIn("80", text)
        self.assertNotIn("19%", text)
        self.assertIn("19", text)
        self.assertIn("Age Limit on Fluoride?", text)
        self.assertIn("Sealants (D1351)", text)
        self.assertIn("Age Limit on Sealants", text)
        self.assertIn("Perm Molars only?", text)
        self.assertIn("D2391 Posterior Composite", text)
        self.assertIn("Fillings Downgrade(D2391)", text)
        self.assertIn("D2740 Posterior Crown:", text)
        self.assertIn("Crowns Downgrade:", text)
        self.assertIn("D2950 Build Up", text)
        self.assertIn("Paid at Prep or Seat Date?", text)
        self.assertIn("Endo D3310", text)
        self.assertIn("Perio Maintenance (D4910)", text)
        self.assertIn("Frequency of D4910 combined", text)
        self.assertIn("D1110?", text)
        self.assertIn("Scaling & Root Planning", text)
        self.assertIn("D4341/D4342", text)
        self.assertIn("How many quads allowed in one", text)
        self.assertIn("D4381 Arestin", text)
        self.assertIn("D4355 FMD", text)
        self.assertIn("D5110 Denture", text)
        self.assertIn("D6010 Implant", text)
        self.assertIn("D6057 Abutment", text)
        self.assertIn("D6058 Implant Crown", text)
        self.assertIn("D7140 Simple Extraction", text)
        self.assertIn("D7210 Surgical Extraction", text)
        self.assertIn("D7953 Bone Graft", text)
        self.assertIn("D9110 Palliative", text)
        self.assertIn("D9223 Sedation", text)
        self.assertIn("D9230 Nitrous", text)
        self.assertIn("D9944 Occlusal", text)
        self.assertIn("Guard/Limitation", text)
        self.assertIn("Orthodontics", text)
        self.assertIn("Age Limits", text)
        self.assertIn("Ortho Lifetime Max", text)
        self.assertIn("Ortho LTM Remaining", text)
        self.assertIn("$500", text)
        self.assertIn("Ortho Deductible", text)
        self.assertIn("History", text)
        self.assertIn("Exam", text)
        self.assertIn("Prophy", text)
        self.assertIn("Bitewings", text)
        self.assertIn("Fluoride", text)
        self.assertIn("Pano/ FMX", text)
        self.assertIn("01/2024", text)
        self.assertIn("02/2024", text)
        self.assertIn("03/2024", text)
        self.assertIn("04/2024", text)
        self.assertIn("05/2024", text)
        self.assertIn("Verified By", text)
        self.assertIn("Agent Smith", text)
        self.assertIn("Date Verified", text)
        self.assertIn("11/28/2026", text)

    def test_extract_pdf_fills_only_missing_fields(self):
        from reportlab.lib.pagesizes import letter
        from reportlab.pdfgen import canvas

        labeled = io.BytesIO()
        page = canvas.Canvas(labeled, pagesize=letter)
        y = 750
        for line in SAMPLE_TEXT.strip().splitlines():
            page.drawString(72, y, line.strip())
            y -= 18
        page.save()
        labeled_pdf = labeled.getvalue()

        response = self.client.post(
            "/imagen-row/extract-pdf",
            data={
                "patient_name": "Keep Me",
                "patient_dob": "",
                "subscriber_name": "",
                "subscriber_dob": "",
                "pms_subscriber_id": "",
                "pms_payer": "Aetna",
                "pdf_source": "denticon",
                "pdf": (io.BytesIO(labeled_pdf), "Keep Me - Aetna.pdf"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(response.status_code, 200)
        payload = response.get_json()
        self.assertEqual(payload["values"]["patient_name"], "Keep Me")
        self.assertNotIn("patient_name", payload["updated"])
        self.assertEqual(payload["values"]["patient_dob"], "01/15/2010")
        self.assertEqual(payload["values"]["pms_payer"], "Aetna")
        self.assertEqual(payload["pms_payer_notice"], "")

    def test_denticon_carrier_payer_mismatch_is_reported(self):
        from reportlab.lib.pagesizes import letter
        from reportlab.pdfgen import canvas

        labeled = io.BytesIO()
        page = canvas.Canvas(labeled, pagesize=letter)
        page.drawString(40, 700, "Carrier")
        page.drawString(300, 700, "Employer")
        page.drawString(40, 682, "ID#: 1537")
        page.drawString(40, 664, "UCCI INN")
        page.drawString(40, 646, "PO Box 69421")
        page.drawString(40, 628, "Harrisburg, PA 17106")
        page.drawString(40, 610, "800-332-0366")
        page.save()
        response = self.client.post(
            "/imagen-row/extract-pdf",
            data={
                "patient_name": "Jane Doe",
                "pms_payer": "DD Michigan",
                "pdf_source": "denticon",
                "pdf": (io.BytesIO(labeled.getvalue()), "Jane Doe - DD Michigan.pdf"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(response.status_code, 200)
        payload = response.get_json()
        self.assertEqual(payload["values"]["pms_payer"], "UCCI INN")
        self.assertEqual(
            payload["values"]["insurance_company_phone"],
            "UCCI INN, 800-332-0366",
        )
        self.assertEqual(
            payload["pms_payer_notice"],
            "DD Michigan insurance is different from actual pdf data",
        )
        self.assertIn("(PMS) Payer", payload["updated"])
        again = self.client.post(
            "/imagen-row/extract-pdf",
            data={
                "patient_name": "Jane Doe",
                "pms_payer": "UCCI INN",
                "pms_payer_link": "DD Michigan",
                "pdf_source": "denticon",
                "pdf": (io.BytesIO(labeled.getvalue()), "Jane Doe - DD Michigan.pdf"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(again.status_code, 200)
        again_payload = again.get_json()
        self.assertEqual(again_payload["values"]["pms_payer"], "UCCI INN")
        self.assertEqual(
            again_payload["pms_payer_notice"],
            "DD Michigan insurance is different from actual pdf data",
        )

    def test_extract_pdf_requires_a_source(self):
        response = self.client.post(
            "/imagen-row/extract-pdf",
            data={
                "patient_name": "Keep Me",
                "pms_payer": "Aetna",
                "pdf": (io.BytesIO(b"%PDF-1.4"), "Keep Me - Aetna.pdf"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(response.status_code, 400)
        self.assertIn("Select a PDF source", response.get_json()["error"])

    def test_metlife_mailing_address_is_the_po_box_after_the_insurance_name(self):
        sample = (
            "We’re here to help\n"
            "Mail Claims to: MetLife Dental Claims, P.O. Box 981282, El Paso TX, 79998\n"
            "1-877-638-3379\n"
        )
        self.assertEqual(
            imagen_row_form._metlife_mailing_address(sample),
            "P.O. Box 981282, El Paso TX, 79998",
        )
        self.assertEqual(imagen_row_form._metlife_mailing_address("no claims line"), "")
        self.assertEqual(
            imagen_row_form._metlife_help_phone(
                "We’re here to help Fax to: 1-859-389-6505 | "
                "Phone: 1-877-MET-DDS9 (1-877-638-3379)"
            ),
            "1-877-638-3379",
        )
        self.assertEqual(
            imagen_row_form._metlife_help_phone("Phone: (1-877-638-3379)"),
            "",
        )
        pages = [
            [
                {"text": "Start", "x0": 737, "x1": 768, "top": 650},
                {"text": "Date", "x0": 771, "x1": 800, "top": 650},
                {"text": "09/13/2025", "x0": 737, "x1": 800, "top": 674},
                {"text": "End", "x0": 737, "x1": 760, "top": 727},
                {"text": "Date", "x0": 765, "x1": 794, "top": 727},
                {"text": "N/A", "x0": 737, "x1": 760, "top": 751},
                {"text": "Employer", "x0": 1010, "x1": 1068, "top": 650},
                {"text": "/", "x0": 1074, "x1": 1080, "top": 650},
                {"text": "Group", "x0": 1083, "x1": 1120, "top": 650},
                {"text": "#", "x0": 1127, "x1": 1138, "top": 650},
                {"text": "Address", "x0": 1284, "x1": 1330, "top": 650},
                {"text": "COUNTY", "x0": 1010, "x1": 1068, "top": 674},
                {"text": "OF", "x0": 1078, "x1": 1096, "top": 674},
                {"text": "RENVILLE", "x0": 1102, "x1": 1160, "top": 674},
                {"text": "500", "x0": 1284, "x1": 1308, "top": 674},
                {"text": "5386886", "x0": 1010, "x1": 1060, "top": 696},
                {"text": "Network", "x0": 1010, "x1": 1060, "top": 737},
                {"text": "PDP", "x0": 1010, "x1": 1040, "top": 761},
                {"text": "Show", "x0": 292, "x1": 333, "top": 990},
                {"text": "Benefit", "x0": 337, "x1": 391, "top": 990},
                {"text": "Maximums", "x0": 395, "x1": 478, "top": 990},
                {"text": "&", "x0": 482, "x1": 494, "top": 990},
                {"text": "Deductibles", "x0": 498, "x1": 587, "top": 990},
                {"text": "for:", "x0": 591, "x1": 617, "top": 990},
                {"text": "In-Network", "x0": 657, "x1": 742, "top": 990},
                {"text": "Show", "x0": 292, "x1": 333, "top": 1018},
                {"text": "Benefit", "x0": 337, "x1": 391, "top": 1018},
                {"text": "&", "x0": 395, "x1": 407, "top": 1018},
                {"text": "Coverage", "x0": 411, "x1": 470, "top": 1018},
                {"text": "Details", "x0": 474, "x1": 520, "top": 1018},
                {"text": "for", "x0": 524, "x1": 545, "top": 1018},
                {"text": "provider:", "x0": 549, "x1": 610, "top": 1018},
                {"text": "Timothy", "x0": 614, "x1": 670, "top": 1018},
                {"text": "Shen", "x0": 674, "x1": 710, "top": 1018},
                {"text": "Plan", "x0": 292, "x1": 355, "top": 3504},
                {"text": "Provisions", "x0": 363, "x1": 513, "top": 3504},
                {"text": "Benefit", "x0": 325, "x1": 389, "top": 3673},
                {"text": "Period", "x0": 393, "x1": 450, "top": 3673},
                {"text": "CALENDAR", "x0": 626, "x1": 717, "top": 3673},
                {"text": "YEAR", "x0": 722, "x1": 765, "top": 3673},
                {"text": "Start", "x0": 626, "x1": 666, "top": 3700},
                {"text": "Date:", "x0": 671, "x1": 715, "top": 3700},
                {"text": "01/01/2026", "x0": 720, "x1": 816, "top": 3700},
                {"text": "End", "x0": 626, "x1": 658, "top": 3727},
                {"text": "Date:", "x0": 662, "x1": 707, "top": 3727},
                {"text": "12/31/2026", "x0": 712, "x1": 808, "top": 3727},
                {"text": "Basis", "x0": 325, "x1": 370, "top": 3778},
                {"text": "of", "x0": 376, "x1": 392, "top": 3778},
                {"text": "payment", "x0": 398, "x1": 470, "top": 3778},
                {"text": "This", "x0": 626, "x1": 665, "top": 3778},
                {"text": "plan", "x0": 670, "x1": 705, "top": 3778},
                {"text": "pays", "x0": 710, "x1": 745, "top": 3778},
                {"text": "at", "x0": 750, "x1": 766, "top": 3778},
                {"text": "Seat", "x0": 771, "x1": 810, "top": 3778},
                {"text": "date", "x0": 815, "x1": 850, "top": 3778},
                {"text": "Ortho", "x0": 325, "x1": 375, "top": 3900},
                {"text": "payment", "x0": 382, "x1": 455, "top": 3900},
                {"text": "method", "x0": 465, "x1": 530, "top": 3900},
                {"text": "Monthly", "x0": 626, "x1": 695, "top": 3900},
                {"text": "Repetitive", "x0": 700, "x1": 790, "top": 3900},
                {"text": "Waiting", "x0": 325, "x1": 393, "top": 3829},
                {"text": "Period", "x0": 398, "x1": 455, "top": 3829},
                {"text": "Basic", "x0": 625, "x1": 670, "top": 3829},
                {"text": "and", "x0": 674, "x1": 706, "top": 3829},
                {"text": "Preventive", "x0": 711, "x1": 799, "top": 3829},
                {"text": "Care:", "x0": 804, "x1": 847, "top": 3829},
                {"text": "No", "x0": 852, "x1": 877, "top": 3829},
                {"text": "waiting", "x0": 882, "x1": 944, "top": 3829},
                {"text": "period", "x0": 949, "x1": 1006, "top": 3829},
                {"text": "Major:", "x0": 625, "x1": 679, "top": 3856},
                {"text": "12", "x0": 684, "x1": 706, "top": 3856},
                {"text": "months", "x0": 711, "x1": 770, "top": 3856},
                {"text": "Coordination", "x0": 325, "x1": 440, "top": 4087},
                {"text": "of", "x0": 444, "x1": 462, "top": 4087},
                {"text": "Benefits", "x0": 467, "x1": 539, "top": 4087},
                {"text": "Rule", "x0": 544, "x1": 583, "top": 4087},
                {"text": "Coordination", "x0": 626, "x1": 736, "top": 4087},
                {"text": "of", "x0": 741, "x1": 758, "top": 4087},
                {"text": "Benefits", "x0": 762, "x1": 831, "top": 4087},
                {"text": "with", "x0": 836, "x1": 872, "top": 4087},
                {"text": "any", "x0": 877, "x1": 908, "top": 4087},
                {"text": "other", "x0": 912, "x1": 958, "top": 4087},
                {"text": "dental", "x0": 963, "x1": 1017, "top": 4087},
                {"text": "plan:", "x0": 1021, "x1": 1063, "top": 4087},
                {"text": "Birthday", "x0": 1068, "x1": 1139, "top": 4087},
                {"text": "rule,", "x0": 1144, "x1": 1182, "top": 4087},
                {"text": "Regular", "x0": 1187, "x1": 1253, "top": 4087},
                {"text": "COB", "x0": 1257, "x1": 1294, "top": 4087},
                {"text": "Missing", "x0": 325, "x1": 393, "top": 4009},
                {"text": "tooth", "x0": 397, "x1": 446, "top": 4009},
                {"text": "Coverage", "x0": 450, "x1": 532, "top": 4009},
                {"text": "Are", "x0": 626, "x1": 654, "top": 4009},
                {"text": "plan", "x0": 659, "x1": 696, "top": 4009},
                {"text": "benefits", "x0": 701, "x1": 769, "top": 4009},
                {"text": "available", "x0": 774, "x1": 848, "top": 4009},
                {"text": "for", "x0": 853, "x1": 877, "top": 4009},
                {"text": "teeth", "x0": 882, "x1": 927, "top": 4009},
                {"text": "lost", "x0": 931, "x1": 962, "top": 4009},
                {"text": "prior", "x0": 967, "x1": 1008, "top": 4009},
                {"text": "to", "x0": 1013, "x1": 1030, "top": 4009},
                {"text": "effective", "x0": 1035, "x1": 1107, "top": 4009},
                {"text": "date:", "x0": 1111, "x1": 1154, "top": 4009},
                {"text": "Yes", "x0": 1159, "x1": 1187, "top": 4009},
                {"text": "Are", "x0": 626, "x1": 654, "top": 4036},
                {"text": "benefits", "x0": 701, "x1": 769, "top": 4036},
                {"text": "available", "x0": 774, "x1": 848, "top": 4036},
                {"text": "congenital", "x0": 882, "x1": 971, "top": 4036},
                {"text": "teeth", "x0": 976, "x1": 1020, "top": 4036},
                {"text": "lost", "x0": 1025, "x1": 1055, "top": 4036},
                {"text": "prior", "x0": 1060, "x1": 1102, "top": 4036},
                {"text": "effective", "x0": 1128, "x1": 1200, "top": 4036},
                {"text": "date:", "x0": 1205, "x1": 1247, "top": 4036},
                {"text": "No", "x0": 1252, "x1": 1280, "top": 4036},
                {"text": "Benefit", "x0": 292, "x1": 397, "top": 1042},
                {"text": "Maximums", "x0": 405, "x1": 566, "top": 1042},
                {"text": "Annual", "x0": 317, "x1": 382, "top": 1138},
                {"text": "Lifetime", "x0": 945, "x1": 1020, "top": 1138},
                {"text": "$", "x0": 838, "x1": 848, "top": 1135},
                {"text": "661.00", "x0": 852, "x1": 907, "top": 1135},
                {"text": "remaining", "x0": 837, "x1": 906, "top": 1157},
                {"text": "$", "x0": 1454, "x1": 1464, "top": 1135},
                {"text": "1800.00", "x0": 1468, "x1": 1535, "top": 1135},
                {"text": "remaining", "x0": 1465, "x1": 1534, "top": 1157},
                {"text": "$", "x0": 635, "x1": 642, "top": 1210},
                {"text": "339.00", "x0": 646, "x1": 691, "top": 1210},
                {"text": "$", "x0": 844, "x1": 852, "top": 1210},
                {"text": "1000.00", "x0": 855, "x1": 907, "top": 1210},
                {"text": "total", "x0": 874, "x1": 906, "top": 1230},
                {"text": "$", "x0": 1472, "x1": 1480, "top": 1210},
                {"text": "2500.00", "x0": 1483, "x1": 1535, "top": 1210},
                {"text": "total", "x0": 1502, "x1": 1534, "top": 1230},
                {"text": "for", "x0": 317, "x1": 336, "top": 1180},
                {"text": "Diagnostic,", "x0": 340, "x1": 413, "top": 1180},
                {"text": "Preventive,", "x0": 417, "x1": 490, "top": 1180},
                {"text": "Restorative,", "x0": 493, "x1": 571, "top": 1180},
                {"text": "Category", "x0": 971, "x1": 1022, "top": 1186},
                {"text": "Orthodontics", "x0": 971, "x1": 1070, "top": 1208},
                {"text": "*", "x0": 296, "x1": 304, "top": 1284},
                {"text": "The", "x0": 308, "x1": 332, "top": 1284},
                {"text": "maximums", "x0": 336, "x1": 409, "top": 1284},
                {"text": "Deductibles", "x0": 292, "x1": 469, "top": 1333},
                {"text": "Annual", "x0": 292, "x1": 366, "top": 1413},
                {"text": "Deductible", "x0": 373, "x1": 489, "top": 1413},
                {"text": "Individual", "x0": 317, "x1": 407, "top": 1473},
                {"text": "Family", "x0": 945, "x1": 1005, "top": 1473},
                {"text": "$", "x0": 845, "x1": 855, "top": 1470},
                {"text": "25.00", "x0": 859, "x1": 907, "top": 1470},
                {"text": "remaining", "x0": 837, "x1": 906, "top": 1492},
                {"text": "$", "x0": 1465, "x1": 1475, "top": 1470},
                {"text": "100.00", "x0": 1479, "x1": 1535, "top": 1470},
                {"text": "remaining", "x0": 1465, "x1": 1534, "top": 1492},
                {"text": "$", "x0": 635, "x1": 642, "top": 1545},
                {"text": "0.00", "x0": 646, "x1": 675, "top": 1545},
                {"text": "$", "x0": 859, "x1": 866, "top": 1545},
                {"text": "50.00", "x0": 870, "x1": 907, "top": 1545},
                {"text": "total", "x0": 874, "x1": 906, "top": 1559},
                {"text": "$", "x0": 1481, "x1": 1489, "top": 1545},
                {"text": "150.00", "x0": 1493, "x1": 1535, "top": 1545},
                {"text": "total", "x0": 1502, "x1": 1534, "top": 1559},
                {"text": "This", "x0": 317, "x1": 344, "top": 1515},
                {"text": "annual", "x0": 348, "x1": 393, "top": 1515},
                {"text": "deductible", "x0": 397, "x1": 466, "top": 1515},
                {"text": "must", "x0": 470, "x1": 503, "top": 1515},
                {"text": "be", "x0": 507, "x1": 523, "top": 1515},
                {"text": "met", "x0": 527, "x1": 553, "top": 1515},
                {"text": "each", "x0": 557, "x1": 588, "top": 1515},
                {"text": "plan", "x0": 317, "x1": 346, "top": 1539},
                {"text": "year", "x0": 350, "x1": 378, "top": 1539},
                {"text": "for", "x0": 382, "x1": 401, "top": 1539},
                {"text": "procedures.", "x0": 405, "x1": 483, "top": 1539},
                {"text": "This", "x0": 945, "x1": 972, "top": 1515},
                {"text": "family", "x0": 976, "x1": 1020, "top": 1515},
                {"text": "copy", "x0": 1024, "x1": 1054, "top": 1515},
                {"text": "*", "x0": 292, "x1": 300, "top": 1613},
                {"text": "No", "x0": 304, "x1": 323, "top": 1613},
                {"text": "deductible", "x0": 327, "x1": 396, "top": 1613},
                {"text": "applies", "x0": 400, "x1": 446, "top": 1613},
                {"text": "Procedure", "x0": 308, "x1": 394, "top": 1783},
                {"text": "Category", "x0": 398, "x1": 476, "top": 1783},
                {"text": "Benefit", "x0": 942, "x1": 1001, "top": 1783},
                {"text": "Level,", "x0": 1006, "x1": 1054, "top": 1783},
                {"text": "In-Network", "x0": 1059, "x1": 1154, "top": 1783},
                {"text": "Benefit", "x0": 1259, "x1": 1318, "top": 1783},
                {"text": "Level,", "x0": 1323, "x1": 1371, "top": 1783},
                {"text": "Out-of-Network", "x0": 1376, "x1": 1511, "top": 1783},
                {"text": "DIAGNOSTIC", "x0": 309, "x1": 461, "top": 1859},
                {"text": "90%", "x0": 942, "x1": 1036, "top": 1848},
                {"text": "70%", "x0": 1259, "x1": 1353, "top": 1848},
                {"text": "PREVENTIVE", "x0": 309, "x1": 454, "top": 1970},
                {"text": "100%", "x0": 942, "x1": 1036, "top": 1971},
                {"text": "80%", "x0": 1259, "x1": 1353, "top": 1971},
                {"text": "Deductible", "x0": 942, "x1": 1028, "top": 2037},
                {"text": "Applies", "x0": 1033, "x1": 1091, "top": 2037},
                {"text": "No", "x0": 1104, "x1": 1126, "top": 2037},
                {"text": "RESTORATIVE", "x0": 309, "x1": 469, "top": 2093},
                {"text": "50%-80%", "x0": 942, "x1": 1114, "top": 2094},
                {"text": "40%-60%", "x0": 1259, "x1": 1431, "top": 2094},
                {"text": "50%", "x0": 942, "x1": 1020, "top": 2559},
                {"text": "40%", "x0": 1259, "x1": 1337, "top": 2559},
                {"text": "PROSTHODONTICS", "x0": 309, "x1": 535, "top": 2570},
                {"text": "(Removable)", "x0": 541, "x1": 677, "top": 2570},
                {"text": "50%", "x0": 942, "x1": 1020, "top": 2805},
                {"text": "PROSTHODONTICS", "x0": 309, "x1": 535, "top": 2816},
                {"text": "(Fixed)", "x0": 541, "x1": 616, "top": 2816},
                {"text": "80%", "x0": 942, "x1": 1020, "top": 2217},
                {"text": "60%", "x0": 1259, "x1": 1337, "top": 2217},
                {"text": "ENDODONTICS", "x0": 309, "x1": 488, "top": 2228},
                {"text": "80%-100%", "x0": 942, "x1": 1129, "top": 2340},
                {"text": "40%-90%", "x0": 1259, "x1": 1446, "top": 2340},
                {"text": "PERIODONTICS", "x0": 309, "x1": 489, "top": 2387},
                {"text": "50%-80%", "x0": 942, "x1": 1114, "top": 2928},
                {"text": "40%-70%", "x0": 1259, "x1": 1431, "top": 2928},
                {"text": "ORAL", "x0": 309, "x1": 374, "top": 2939},
                {"text": "AND", "x0": 378, "x1": 431, "top": 2939},
                {"text": "MAXILLOFACIAL", "x0": 437, "x1": 630, "top": 2939},
                {"text": "SURGERY", "x0": 635, "x1": 744, "top": 2939},
                {"text": "ORTHODONTICS", "x0": 309, "x1": 490, "top": 3100},
                {"text": "55%", "x0": 942, "x1": 1020, "top": 3100},
                {"text": "35%", "x0": 1259, "x1": 1337, "top": 3100},
                {"text": "Deductible", "x0": 942, "x1": 1029, "top": 3155},
                {"text": "Applies", "x0": 1033, "x1": 1092, "top": 3155},
                {"text": ":", "x0": 1096, "x1": 1100, "top": 3155},
                {"text": "Yes", "x0": 1104, "x1": 1129, "top": 3155},
                {"text": "Deductible", "x0": 1259, "x1": 1346, "top": 3155},
                {"text": "Applies", "x0": 1350, "x1": 1409, "top": 3155},
                {"text": ":", "x0": 1413, "x1": 1417, "top": 3155},
                {"text": "No", "x0": 1421, "x1": 1443, "top": 3155},
                {"text": "Search", "x0": 312, "x1": 368, "top": 5000},
                {"text": "procedures", "x0": 374, "x1": 468, "top": 5000},
                {"text": "by", "x0": 474, "x1": 494, "top": 5000},
                {"text": "ADA", "x0": 499, "x1": 534, "top": 5000},
                {"text": "codes", "x0": 540, "x1": 590, "top": 5000},
                {"text": "D0120,D0140,D0150", "x0": 549, "x1": 760, "top": 5080},
                {"text": "Procedure", "x0": 323, "x1": 400, "top": 5100},
                {"text": "Benefit", "x0": 1239, "x1": 1300, "top": 5100},
                {"text": "Patient", "x0": 1365, "x1": 1420, "top": 5100},
                {"text": "Code", "x0": 323, "x1": 360, "top": 5124},
                {"text": "Level", "x0": 1239, "x1": 1280, "top": 5124},
                {"text": "Responsibility", "x0": 1365, "x1": 1480, "top": 5124},
                {"text": "Age", "x0": 808, "x1": 838, "top": 5100},
                {"text": "Last", "x0": 881, "x1": 914, "top": 5100},
                {"text": "Date", "x0": 918, "x1": 955, "top": 5100},
                {"text": "Of", "x0": 959, "x1": 978, "top": 5100},
                {"text": "Frequency", "x0": 651, "x1": 732, "top": 5112},
                {"text": "Deductible", "x0": 1003, "x1": 1080, "top": 5112},
                {"text": "Limit", "x0": 736, "x1": 776, "top": 5112},
                {"text": "Limit", "x0": 808, "x1": 848, "top": 5124},
                {"text": "Service", "x0": 881, "x1": 940, "top": 5124},
                {"text": "2", "x0": 651, "x1": 660, "top": 5188},
                {"text": "TIMES", "x0": 664, "x1": 710, "top": 5188},
                {"text": "IN", "x0": 715, "x1": 732, "top": 5188},
                {"text": "1", "x0": 736, "x1": 746, "top": 5188},
                {"text": "D0120", "x0": 324, "x1": 380, "top": 5200},
                {"text": "0-99", "x0": 808, "x1": 841, "top": 5200},
                {"text": "01/15/26", "x0": 881, "x1": 948, "top": 5200},
                {"text": "NO", "x0": 1003, "x1": 1027, "top": 5200},
                {"text": "100%", "x0": 1239, "x1": 1285, "top": 5200},
                {"text": "0%", "x0": 1365, "x1": 1390, "top": 5200},
                {"text": "CALENDAR", "x0": 651, "x1": 732, "top": 5212},
                {"text": "YEAR", "x0": 736, "x1": 774, "top": 5212},
                {"text": "1", "x0": 651, "x1": 660, "top": 5268},
                {"text": "TIME", "x0": 664, "x1": 702, "top": 5268},
                {"text": "IN", "x0": 706, "x1": 724, "top": 5268},
                {"text": "36", "x0": 728, "x1": 746, "top": 5268},
                {"text": "D0140*", "x0": 324, "x1": 390, "top": 5280},
                {"text": "01/15/26", "x0": 881, "x1": 948, "top": 5280},
                {"text": "NO", "x0": 1003, "x1": 1027, "top": 5280},
                {"text": "80%", "x0": 1239, "x1": 1280, "top": 5280},
                {"text": "MONTHS", "x0": 651, "x1": 719, "top": 5292},
                {"text": "D0150", "x0": 324, "x1": 380, "top": 5312},
                {"text": "01/15/26", "x0": 881, "x1": 948, "top": 5312},
                {"text": "NO", "x0": 1003, "x1": 1027, "top": 5312},
                {"text": "1", "x0": 651, "x1": 660, "top": 5348},
                {"text": "TIME", "x0": 664, "x1": 702, "top": 5348},
                {"text": "IN", "x0": 706, "x1": 724, "top": 5348},
                {"text": "60", "x0": 728, "x1": 746, "top": 5348},
                {"text": "D0210", "x0": 324, "x1": 380, "top": 5360},
                {"text": "90%", "x0": 1239, "x1": 1285, "top": 5360},
                {"text": "0%", "x0": 1365, "x1": 1390, "top": 5360},
                {"text": "MONTHS", "x0": 651, "x1": 719, "top": 5372},
                {"text": "2", "x0": 651, "x1": 660, "top": 5428},
                {"text": "TIMES", "x0": 664, "x1": 710, "top": 5428},
                {"text": "IN", "x0": 715, "x1": 732, "top": 5428},
                {"text": "1", "x0": 736, "x1": 746, "top": 5428},
                {"text": "D0330", "x0": 324, "x1": 380, "top": 5440},
                {"text": "CALENDAR", "x0": 651, "x1": 732, "top": 5452},
                {"text": "YEAR", "x0": 736, "x1": 774, "top": 5452},
                {"text": "D0220", "x0": 324, "x1": 380, "top": 5520},
                {"text": "No", "x0": 651, "x1": 672, "top": 5520},
                {"text": "Limitations", "x0": 677, "x1": 760, "top": 5520},
                {"text": "0-99", "x0": 808, "x1": 841, "top": 5520},
                {"text": "70%", "x0": 1239, "x1": 1280, "top": 5520},
                {"text": "0%", "x0": 1365, "x1": 1390, "top": 5520},
                {"text": "1", "x0": 651, "x1": 660, "top": 5588},
                {"text": "TIME", "x0": 664, "x1": 702, "top": 5588},
                {"text": "IN", "x0": 706, "x1": 724, "top": 5588},
                {"text": "1", "x0": 728, "x1": 737, "top": 5588},
                {"text": "D0274", "x0": 324, "x1": 380, "top": 5600},
                {"text": "0-99", "x0": 808, "x1": 841, "top": 5600},
                {"text": "60%", "x0": 1239, "x1": 1280, "top": 5600},
                {"text": "0%", "x0": 1365, "x1": 1390, "top": 5600},
                {"text": "CALENDAR", "x0": 651, "x1": 732, "top": 5612},
                {"text": "YEAR", "x0": 736, "x1": 774, "top": 5612},
                {"text": "D1110", "x0": 324, "x1": 380, "top": 5680},
                {"text": "0-99", "x0": 808, "x1": 841, "top": 5680},
                {"text": "40%", "x0": 1239, "x1": 1280, "top": 5680},
                {"text": "0%", "x0": 1365, "x1": 1390, "top": 5680},
                {"text": "4", "x0": 651, "x1": 660, "top": 5668},
                {"text": "TIMES", "x0": 664, "x1": 710, "top": 5668},
                {"text": "IN", "x0": 715, "x1": 732, "top": 5668},
                {"text": "1", "x0": 736, "x1": 746, "top": 5668},
                {"text": "CALENDAR", "x0": 651, "x1": 732, "top": 5692},
                {"text": "YEAR", "x0": 736, "x1": 774, "top": 5692},
                {"text": "1", "x0": 651, "x1": 660, "top": 5748},
                {"text": "TIME", "x0": 664, "x1": 702, "top": 5748},
                {"text": "IN", "x0": 706, "x1": 724, "top": 5748},
                {"text": "6", "x0": 728, "x1": 737, "top": 5748},
                {"text": "D1120", "x0": 324, "x1": 380, "top": 5760},
                {"text": "30%", "x0": 1239, "x1": 1280, "top": 5760},
                {"text": "MONTHS", "x0": 651, "x1": 719, "top": 5772},
                {"text": "1", "x0": 651, "x1": 660, "top": 5828},
                {"text": "TIME", "x0": 664, "x1": 702, "top": 5828},
                {"text": "IN", "x0": 706, "x1": 724, "top": 5828},
                {"text": "12", "x0": 728, "x1": 746, "top": 5828},
                {"text": "D1206", "x0": 324, "x1": 380, "top": 5840},
                {"text": "0-19", "x0": 808, "x1": 841, "top": 5840},
                {"text": "55%", "x0": 1239, "x1": 1280, "top": 5840},
                {"text": "0%", "x0": 1365, "x1": 1390, "top": 5840},
                {"text": "MONTHS", "x0": 651, "x1": 719, "top": 5852},
                {"text": "D1351", "x0": 324, "x1": 380, "top": 5920},
                {"text": "0-16", "x0": 808, "x1": 841, "top": 5920},
                {"text": "45%", "x0": 1239, "x1": 1280, "top": 5920},
                {"text": "0%", "x0": 1365, "x1": 1390, "top": 5920},
                {"text": "1", "x0": 651, "x1": 660, "top": 5908},
                {"text": "TIME", "x0": 664, "x1": 702, "top": 5908},
                {"text": "IN", "x0": 706, "x1": 724, "top": 5908},
                {"text": "3", "x0": 728, "x1": 737, "top": 5908},
                {"text": "CALENDAR", "x0": 742, "x1": 800, "top": 5908},
                {"text": "YEARS,", "x0": 651, "x1": 703, "top": 5932},
                {"text": "PERMANENT", "x0": 707, "x1": 790, "top": 5932},
                {"text": "MOLARS", "x0": 651, "x1": 716, "top": 5944},
                {"text": "ONLY,", "x0": 721, "x1": 766, "top": 5944},
                {"text": "EXCLUDING", "x0": 651, "x1": 740, "top": 5952},
                {"text": "WISDOM", "x0": 745, "x1": 800, "top": 5952},
                {"text": "TEETH", "x0": 651, "x1": 700, "top": 5956},
                {"text": "D2391", "x0": 324, "x1": 380, "top": 6040},
                {"text": "35%", "x0": 1239, "x1": 1280, "top": 6040},
                {"text": "0%", "x0": 1365, "x1": 1390, "top": 6040},
                {"text": "2", "x0": 651, "x1": 660, "top": 6028},
                {"text": "TIMES", "x0": 664, "x1": 710, "top": 6028},
                {"text": "IN", "x0": 715, "x1": 732, "top": 6028},
                {"text": "24", "x0": 736, "x1": 754, "top": 6028},
                {"text": "MONTHS", "x0": 651, "x1": 719, "top": 6052},
                {"text": "D3310", "x0": 324, "x1": 380, "top": 6160},
                {"text": "0-99", "x0": 808, "x1": 841, "top": 6160},
                {"text": "65%", "x0": 1239, "x1": 1280, "top": 6160},
                {"text": "20%", "x0": 1365, "x1": 1390, "top": 6160},
                {"text": "1", "x0": 651, "x1": 660, "top": 6148},
                {"text": "TIME", "x0": 664, "x1": 702, "top": 6148},
                {"text": "IN", "x0": 706, "x1": 724, "top": 6148},
                {"text": "48", "x0": 728, "x1": 746, "top": 6148},
                {"text": "MONTHS", "x0": 651, "x1": 719, "top": 6172},
                {"text": "D7140", "x0": 324, "x1": 380, "top": 6280},
                {"text": "25%", "x0": 1239, "x1": 1280, "top": 6280},
                {"text": "15%", "x0": 1365, "x1": 1390, "top": 6280},
                {"text": "2", "x0": 651, "x1": 660, "top": 6268},
                {"text": "TIMES", "x0": 664, "x1": 710, "top": 6268},
                {"text": "IN", "x0": 715, "x1": 732, "top": 6268},
                {"text": "12", "x0": 736, "x1": 754, "top": 6268},
                {"text": "MONTHS", "x0": 651, "x1": 719, "top": 6292},
                {"text": "D7210", "x0": 324, "x1": 380, "top": 6400},
                {"text": "75%", "x0": 1239, "x1": 1280, "top": 6400},
                {"text": "5%", "x0": 1365, "x1": 1390, "top": 6400},
                {"text": "3", "x0": 651, "x1": 660, "top": 6388},
                {"text": "TIMES", "x0": 664, "x1": 710, "top": 6388},
                {"text": "IN", "x0": 715, "x1": 732, "top": 6388},
                {"text": "12", "x0": 736, "x1": 754, "top": 6388},
                {"text": "MONTHS", "x0": 651, "x1": 719, "top": 6412},
                {"text": "D7953", "x0": 324, "x1": 380, "top": 6520},
                {"text": "85%", "x0": 1239, "x1": 1280, "top": 6520},
                {"text": "10%", "x0": 1365, "x1": 1390, "top": 6520},
                {"text": "1", "x0": 651, "x1": 660, "top": 6508},
                {"text": "TIME", "x0": 664, "x1": 702, "top": 6508},
                {"text": "IN", "x0": 706, "x1": 724, "top": 6508},
                {"text": "84", "x0": 728, "x1": 746, "top": 6508},
                {"text": "MONTHS", "x0": 651, "x1": 719, "top": 6532},
                {"text": "D4910", "x0": 324, "x1": 380, "top": 6640},
                {"text": "95%", "x0": 1239, "x1": 1280, "top": 6640},
                {"text": "12%", "x0": 1365, "x1": 1390, "top": 6640},
                {"text": "2", "x0": 651, "x1": 660, "top": 6628},
                {"text": "TIMES", "x0": 664, "x1": 710, "top": 6628},
                {"text": "IN", "x0": 715, "x1": 732, "top": 6628},
                {"text": "3", "x0": 736, "x1": 746, "top": 6628},
                {"text": "MONTHS", "x0": 651, "x1": 719, "top": 6652},
                {"text": "D4341", "x0": 324, "x1": 380, "top": 6760},
                {"text": "88%", "x0": 1239, "x1": 1280, "top": 6760},
                {"text": "18%", "x0": 1365, "x1": 1390, "top": 6760},
                {"text": "5", "x0": 651, "x1": 660, "top": 6748},
                {"text": "TIMES", "x0": 664, "x1": 710, "top": 6748},
                {"text": "IN", "x0": 715, "x1": 732, "top": 6748},
                {"text": "12", "x0": 736, "x1": 754, "top": 6748},
                {"text": "MONTHS", "x0": 651, "x1": 719, "top": 6772},
                {"text": "D4381", "x0": 324, "x1": 380, "top": 6880},
                {"text": "77%", "x0": 1239, "x1": 1280, "top": 6880},
                {"text": "22%", "x0": 1365, "x1": 1390, "top": 6880},
                {"text": "6", "x0": 651, "x1": 660, "top": 6868},
                {"text": "TIMES", "x0": 664, "x1": 710, "top": 6868},
                {"text": "IN", "x0": 715, "x1": 732, "top": 6868},
                {"text": "12", "x0": 736, "x1": 754, "top": 6868},
                {"text": "MONTHS", "x0": 651, "x1": 719, "top": 6892},
                {"text": "D4355", "x0": 324, "x1": 380, "top": 7000},
                {"text": "62%", "x0": 1239, "x1": 1280, "top": 7000},
                {"text": "14%", "x0": 1365, "x1": 1390, "top": 7000},
                {"text": "4", "x0": 651, "x1": 660, "top": 6988},
                {"text": "TIMES", "x0": 664, "x1": 710, "top": 6988},
                {"text": "IN", "x0": 715, "x1": 732, "top": 6988},
                {"text": "36", "x0": 736, "x1": 754, "top": 6988},
                {"text": "MONTHS", "x0": 651, "x1": 719, "top": 7012},
                {"text": "D2740", "x0": 324, "x1": 380, "top": 7120},
                {"text": "42%", "x0": 1239, "x1": 1280, "top": 7120},
                {"text": "8%", "x0": 1365, "x1": 1390, "top": 7120},
                {"text": "1", "x0": 651, "x1": 660, "top": 7108},
                {"text": "TIME", "x0": 664, "x1": 710, "top": 7108},
                {"text": "IN", "x0": 715, "x1": 732, "top": 7108},
                {"text": "10", "x0": 736, "x1": 754, "top": 7108},
                {"text": "YEARS", "x0": 651, "x1": 710, "top": 7132},
                {"text": "D2950", "x0": 324, "x1": 380, "top": 7240},
                {"text": "33%", "x0": 1239, "x1": 1280, "top": 7240},
                {"text": "17%", "x0": 1365, "x1": 1390, "top": 7240},
                {"text": "2", "x0": 651, "x1": 660, "top": 7228},
                {"text": "TIMES", "x0": 664, "x1": 710, "top": 7228},
                {"text": "IN", "x0": 715, "x1": 732, "top": 7228},
                {"text": "10", "x0": 736, "x1": 754, "top": 7228},
                {"text": "YEARS", "x0": 651, "x1": 710, "top": 7252},
                {"text": "D5110", "x0": 324, "x1": 380, "top": 7360},
                {"text": "28%", "x0": 1239, "x1": 1280, "top": 7360},
                {"text": "9%", "x0": 1365, "x1": 1390, "top": 7360},
                {"text": "1", "x0": 651, "x1": 660, "top": 7348},
                {"text": "TIME", "x0": 664, "x1": 710, "top": 7348},
                {"text": "IN", "x0": 715, "x1": 732, "top": 7348},
                {"text": "8", "x0": 736, "x1": 754, "top": 7348},
                {"text": "YEARS", "x0": 651, "x1": 710, "top": 7372},
                {"text": "D6010", "x0": 324, "x1": 380, "top": 7480},
                {"text": "48%", "x0": 1239, "x1": 1280, "top": 7480},
                {"text": "11%", "x0": 1365, "x1": 1390, "top": 7480},
                {"text": "3", "x0": 651, "x1": 660, "top": 7468},
                {"text": "TIMES", "x0": 664, "x1": 710, "top": 7468},
                {"text": "IN", "x0": 715, "x1": 732, "top": 7468},
                {"text": "8", "x0": 736, "x1": 754, "top": 7468},
                {"text": "YEARS", "x0": 651, "x1": 710, "top": 7492},
                {"text": "D6057", "x0": 324, "x1": 380, "top": 7600},
                {"text": "36%", "x0": 1239, "x1": 1280, "top": 7600},
                {"text": "7%", "x0": 1365, "x1": 1390, "top": 7600},
                {"text": "4", "x0": 651, "x1": 660, "top": 7588},
                {"text": "TIMES", "x0": 664, "x1": 710, "top": 7588},
                {"text": "IN", "x0": 715, "x1": 732, "top": 7588},
                {"text": "8", "x0": 736, "x1": 754, "top": 7588},
                {"text": "YEARS", "x0": 651, "x1": 710, "top": 7612},
                {"text": "D6058", "x0": 324, "x1": 380, "top": 7720},
                {"text": "52%", "x0": 1239, "x1": 1280, "top": 7720},
                {"text": "13%", "x0": 1365, "x1": 1390, "top": 7720},
                {"text": "5", "x0": 651, "x1": 660, "top": 7708},
                {"text": "TIMES", "x0": 664, "x1": 710, "top": 7708},
                {"text": "IN", "x0": 715, "x1": 732, "top": 7708},
                {"text": "8", "x0": 736, "x1": 754, "top": 7708},
                {"text": "YEARS", "x0": 651, "x1": 710, "top": 7732},
                {"text": "D9110", "x0": 324, "x1": 380, "top": 7840},
                {"text": "44%", "x0": 1239, "x1": 1280, "top": 7840},
                {"text": "19%", "x0": 1365, "x1": 1390, "top": 7840},
                {"text": "6", "x0": 651, "x1": 660, "top": 7828},
                {"text": "TIMES", "x0": 664, "x1": 710, "top": 7828},
                {"text": "IN", "x0": 715, "x1": 732, "top": 7828},
                {"text": "8", "x0": 736, "x1": 754, "top": 7828},
                {"text": "YEARS", "x0": 651, "x1": 710, "top": 7852},
                {"text": "D9223", "x0": 324, "x1": 380, "top": 7960},
                {"text": "58%", "x0": 1239, "x1": 1280, "top": 7960},
                {"text": "21%", "x0": 1365, "x1": 1390, "top": 7960},
                {"text": "7", "x0": 651, "x1": 660, "top": 7948},
                {"text": "TIMES", "x0": 664, "x1": 710, "top": 7948},
                {"text": "IN", "x0": 715, "x1": 732, "top": 7948},
                {"text": "8", "x0": 736, "x1": 754, "top": 7948},
                {"text": "YEARS", "x0": 651, "x1": 710, "top": 7972},
                {"text": "D9230", "x0": 324, "x1": 380, "top": 8080},
                {"text": "64%", "x0": 1239, "x1": 1280, "top": 8080},
                {"text": "23%", "x0": 1365, "x1": 1390, "top": 8080},
                {"text": "*NOT", "x0": 651, "x1": 690, "top": 8068},
                {"text": "COVERED", "x0": 697, "x1": 770, "top": 8092},
                {"text": "D9944", "x0": 324, "x1": 380, "top": 8120},
                {"text": "72%", "x0": 1239, "x1": 1280, "top": 8120},
                {"text": "27%", "x0": 1365, "x1": 1390, "top": 8120},
                {"text": "1", "x0": 651, "x1": 660, "top": 8108},
                {"text": "TIME", "x0": 664, "x1": 710, "top": 8108},
                {"text": "IN", "x0": 715, "x1": 732, "top": 8108},
                {"text": "4", "x0": 736, "x1": 754, "top": 8108},
                {"text": "YEARS", "x0": 651, "x1": 710, "top": 8132},
                {"text": "PERIODONTAL", "x0": 317, "x1": 470, "top": 8200},
                {"text": "SCALING/", "x0": 492, "x1": 580, "top": 8200},
                {"text": "ROOT", "x0": 617, "x1": 670, "top": 8200},
                {"text": "IN-NETWORK", "x0": 740, "x1": 860, "top": 8200},
                {"text": "PLANING", "x0": 317, "x1": 400, "top": 8236},
                {"text": "Frequency", "x0": 317, "x1": 390, "top": 8300},
                {"text": "Limit:", "x0": 403, "x1": 445, "top": 8300},
                {"text": "2", "x0": 451, "x1": 465, "top": 8300},
                {"text": "QUADS", "x0": 470, "x1": 530, "top": 8300},
                {"text": "Deductible", "x0": 908, "x1": 990, "top": 8300},
                {"text": "YES", "x0": 1039, "x1": 1070, "top": 8300},
                {"text": "PERIODONTAL", "x0": 317, "x1": 470, "top": 8400},
                {"text": "MAINTENANCE", "x0": 492, "x1": 640, "top": 8400},
                {"text": "IN-NETWORK", "x0": 740, "x1": 860, "top": 8400},
                {"text": "Frequency", "x0": 317, "x1": 390, "top": 8480},
                {"text": "Limit:", "x0": 403, "x1": 445, "top": 8480},
                {"text": "9", "x0": 451, "x1": 465, "top": 8480},
                {"text": "TIMES", "x0": 470, "x1": 530, "top": 8480},
                {"text": "Alternate", "x0": 325, "x1": 412, "top": 4138},
                {"text": "Benefits", "x0": 416, "x1": 500, "top": 4138},
                {"text": "This", "x0": 625, "x1": 660, "top": 4138},
                {"text": "plan", "x0": 665, "x1": 700, "top": 4138},
                {"text": "provides", "x0": 706, "x1": 770, "top": 4138},
                {"text": "composite", "x0": 1174, "x1": 1260, "top": 4138},
                {"text": "fillings", "x0": 1267, "x1": 1320, "top": 4138},
                {"text": "performed", "x0": 1328, "x1": 1410, "top": 4138},
                {"text": "on", "x0": 1423, "x1": 1445, "top": 4138},
                {"text": "molar", "x0": 1450, "x1": 1490, "top": 4138},
                {"text": "teeth:", "x0": 625, "x1": 670, "top": 4165},
                {"text": "No", "x0": 679, "x1": 705, "top": 4165},
                {"text": "This", "x0": 625, "x1": 660, "top": 4192},
                {"text": "plan", "x0": 665, "x1": 700, "top": 4192},
                {"text": "provides", "x0": 706, "x1": 770, "top": 4192},
                {"text": "porcelain", "x0": 1195, "x1": 1270, "top": 4192},
                {"text": "teeth:", "x0": 625, "x1": 670, "top": 4219},
                {"text": "Yes", "x0": 679, "x1": 710, "top": 4219},
                {"text": "This", "x0": 625, "x1": 660, "top": 4246},
                {"text": "plan", "x0": 665, "x1": 700, "top": 4246},
                {"text": "provides", "x0": 706, "x1": 770, "top": 4246},
                {"text": "crowns", "x0": 1365, "x1": 1425, "top": 4246},
                {"text": "bicuspid", "x0": 1456, "x1": 1520, "top": 4246},
                {"text": "teeth:", "x0": 625, "x1": 670, "top": 4273},
                {"text": "No", "x0": 680, "x1": 705, "top": 4273},
                {"text": "Cleanings", "x0": 325, "x1": 410, "top": 4636},
                {"text": "and", "x0": 416, "x1": 448, "top": 4636},
                {"text": "Periodontal", "x0": 454, "x1": 560, "top": 4636},
                {"text": "This", "x0": 625, "x1": 660, "top": 4636},
                {"text": "plan", "x0": 665, "x1": 700, "top": 4636},
                {"text": "combines", "x0": 706, "x1": 780, "top": 4636},
                {"text": "the", "x0": 793, "x1": 820, "top": 4636},
                {"text": "frequency", "x0": 825, "x1": 910, "top": 4636},
                {"text": "limitation", "x0": 915, "x1": 995, "top": 4636},
                {"text": "for", "x0": 1000, "x1": 1024, "top": 4636},
                {"text": "cleanings", "x0": 1029, "x1": 1108, "top": 4636},
                {"text": "and", "x0": 1114, "x1": 1146, "top": 4636},
                {"text": "periodontal", "x0": 1151, "x1": 1248, "top": 4636},
                {"text": "maintenance", "x0": 1254, "x1": 1360, "top": 4636},
                {"text": "visits.", "x0": 1369, "x1": 1416, "top": 4636},
                {"text": "The", "x0": 1421, "x1": 1450, "top": 4636},
                {"text": "Maintenance", "x0": 325, "x1": 430, "top": 4663},
                {"text": "combined", "x0": 625, "x1": 710, "top": 4663},
                {"text": "limit", "x0": 715, "x1": 752, "top": 4663},
                {"text": "is", "x0": 757, "x1": 770, "top": 4663},
                {"text": "4", "x0": 774, "x1": 786, "top": 4663},
                {"text": "EXTRA", "x0": 625, "x1": 680, "top": 4720},
            ]
        ]
        self.assertEqual(
            imagen_row_form._metlife_employer_group(pages),
            ("COUNTY OF RENVILLE", "5386886"),
        )
        self.assertEqual(imagen_row_form._metlife_start_date(pages), "09/13/2025")
        self.assertEqual(
            imagen_row_form._metlife_provider_network_status(pages),
            "In-Network",
        )
        self.assertEqual(
            imagen_row_form._metlife_benefit_period_year(pages),
            "01/01 - 12/31",
        )
        self.assertEqual(imagen_row_form._metlife_missing_tooth_clause(pages), "No")
        self.assertEqual(
            imagen_row_form._metlife_missing_tooth_clause(
                [
                    [
                        {"text": "Plan", "x0": 292, "x1": 355, "top": 3504},
                        {"text": "Provisions", "x0": 363, "x1": 513, "top": 3504},
                        {"text": "Are", "x0": 626, "x1": 654, "top": 4009},
                        {"text": "benefits", "x0": 701, "x1": 769, "top": 4009},
                        {"text": "available", "x0": 774, "x1": 848, "top": 4009},
                        {"text": "teeth", "x0": 882, "x1": 927, "top": 4009},
                        {"text": "lost", "x0": 931, "x1": 962, "top": 4009},
                        {"text": "prior", "x0": 967, "x1": 1008, "top": 4009},
                        {"text": "effective", "x0": 1035, "x1": 1107, "top": 4009},
                        {"text": "date:", "x0": 1111, "x1": 1154, "top": 4009},
                        {"text": "No", "x0": 1159, "x1": 1187, "top": 4009},
                    ]
                ]
            ),
            "Yes",
        )
        self.assertEqual(
            imagen_row_form._metlife_waiting_periods(pages),
            "No waiting period",
        )
        self.assertEqual(
            imagen_row_form._metlife_paid_at_prep_or_seat(pages),
            "This plan pays at Seat date",
        )
        self.assertEqual(
            imagen_row_form._metlife_coordination_of_benefits(pages),
            "Standard",
        )
        self.assertEqual(imagen_row_form._metlife_fillings_downgrade(pages), "No")
        self.assertEqual(imagen_row_form._metlife_crowns_downgrade(pages), "No")
        self.assertEqual(
            imagen_row_form._metlife_d4910_combined(pages),
            "This plan combines the frequency limitation for cleanings and "
            "periodontal maintenance visits. The combined limit is 4",
        )
        self.assertEqual(
            imagen_row_form._metlife_fillings_downgrade(
                [
                    [
                        {"text": "Plan", "x0": 292, "x1": 355, "top": 3504},
                        {"text": "Provisions", "x0": 363, "x1": 513, "top": 3504},
                        {"text": "Alternate", "x0": 325, "x1": 412, "top": 4138},
                        {"text": "Benefits", "x0": 416, "x1": 500, "top": 4138},
                        {"text": "composite", "x0": 1174, "x1": 1260, "top": 4138},
                        {"text": "fillings", "x0": 1267, "x1": 1320, "top": 4138},
                        {"text": "teeth:", "x0": 625, "x1": 670, "top": 4165},
                        {"text": "Yes", "x0": 679, "x1": 710, "top": 4165},
                    ]
                ]
            ),
            "Yes",
        )
        self.assertEqual(
            imagen_row_form._metlife_crowns_downgrade(
                [
                    [
                        {"text": "Plan", "x0": 292, "x1": 355, "top": 3504},
                        {"text": "Provisions", "x0": 363, "x1": 513, "top": 3504},
                        {"text": "Alternate", "x0": 325, "x1": 412, "top": 4138},
                        {"text": "Benefits", "x0": 416, "x1": 500, "top": 4138},
                        {"text": "porcelain", "x0": 1195, "x1": 1270, "top": 4192},
                        {"text": "teeth:", "x0": 625, "x1": 670, "top": 4219},
                        {"text": "Yes", "x0": 679, "x1": 710, "top": 4219},
                        {"text": "crowns", "x0": 1365, "x1": 1425, "top": 4246},
                        {"text": "bicuspid", "x0": 1456, "x1": 1520, "top": 4246},
                        {"text": "teeth:", "x0": 625, "x1": 670, "top": 4273},
                        {"text": "Yes", "x0": 680, "x1": 710, "top": 4273},
                    ]
                ]
            ),
            "Yes",
        )
        self.assertEqual(
            imagen_row_form._metlife_coordination_of_benefits(
                [
                    [
                        {"text": "Plan", "x0": 292, "x1": 355, "top": 3504},
                        {"text": "Provisions", "x0": 363, "x1": 513, "top": 3504},
                        {"text": "Coordination", "x0": 325, "x1": 440, "top": 4087},
                        {"text": "of", "x0": 444, "x1": 462, "top": 4087},
                        {"text": "Benefits", "x0": 467, "x1": 539, "top": 4087},
                        {"text": "Rule", "x0": 544, "x1": 583, "top": 4087},
                        {"text": "Coordination", "x0": 626, "x1": 736, "top": 4087},
                        {"text": "of", "x0": 741, "x1": 758, "top": 4087},
                        {"text": "Benefits", "x0": 762, "x1": 831, "top": 4087},
                        {"text": "with", "x0": 836, "x1": 872, "top": 4087},
                        {"text": "any", "x0": 877, "x1": 908, "top": 4087},
                        {"text": "other", "x0": 912, "x1": 958, "top": 4087},
                        {"text": "dental", "x0": 963, "x1": 1017, "top": 4087},
                        {"text": "plan:", "x0": 1021, "x1": 1063, "top": 4087},
                        {"text": "non", "x0": 1068, "x1": 1100, "top": 4087},
                        {"text": "dup", "x0": 1105, "x1": 1136, "top": 4087},
                    ]
                ]
            ),
            "non dup",
        )
        self.assertEqual(imagen_row_form._metlife_periodic_exams(pages), "100%")
        self.assertEqual(
            imagen_row_form._metlife_periodic_exams_limitations(pages),
            "2 TIMES IN 1 CALENDAR YEAR",
        )
        self.assertEqual(imagen_row_form._metlife_limited_exams(pages), "80%")
        self.assertEqual(
            imagen_row_form._metlife_limited_exams_limitations(pages),
            "1 TIME IN 36 MONTHS",
        )
        self.assertEqual(
            imagen_row_form._metlife_exam_history(pages),
            "Last DOS 01/15/26",
        )
        different_dates = [
            [
                {"text": "Search", "x0": 312, "x1": 368, "top": 5000},
                {"text": "procedures", "x0": 374, "x1": 468, "top": 5000},
                {"text": "by", "x0": 474, "x1": 494, "top": 5000},
                {"text": "ADA", "x0": 499, "x1": 534, "top": 5000},
                {"text": "codes", "x0": 540, "x1": 590, "top": 5000},
                {"text": "Procedure", "x0": 323, "x1": 400, "top": 5100},
                {"text": "Last", "x0": 881, "x1": 914, "top": 5100},
                {"text": "Code", "x0": 323, "x1": 360, "top": 5124},
                {"text": "Service", "x0": 881, "x1": 940, "top": 5124},
                {"text": "Deductible", "x0": 1003, "x1": 1080, "top": 5112},
                {"text": "D0120", "x0": 324, "x1": 380, "top": 5200},
                {"text": "01/01/26", "x0": 881, "x1": 948, "top": 5200},
                {"text": "D0140*", "x0": 324, "x1": 390, "top": 5280},
                {"text": "02/02/26", "x0": 881, "x1": 948, "top": 5280},
                {"text": "D0150", "x0": 324, "x1": 380, "top": 5360},
                {"text": "03/03/26", "x0": 881, "x1": 948, "top": 5360},
            ]
        ]
        self.assertEqual(
            imagen_row_form._metlife_exam_history(different_dates),
            "Last DOS D0120 01/01/26, Last DOS D0140* 02/02/26, Last DOS D0150 03/03/26",
        )
        no_history = [
            [
                {"text": "Search", "x0": 312, "x1": 368, "top": 5000},
                {"text": "procedures", "x0": 374, "x1": 468, "top": 5000},
                {"text": "by", "x0": 474, "x1": 494, "top": 5000},
                {"text": "ADA", "x0": 499, "x1": 534, "top": 5000},
                {"text": "codes", "x0": 540, "x1": 590, "top": 5000},
                {"text": "Procedure", "x0": 323, "x1": 400, "top": 5100},
                {"text": "Last", "x0": 881, "x1": 914, "top": 5100},
                {"text": "Code", "x0": 323, "x1": 360, "top": 5124},
                {"text": "Service", "x0": 881, "x1": 940, "top": 5124},
                {"text": "D0120", "x0": 324, "x1": 380, "top": 5200},
                {"text": "-", "x0": 881, "x1": 890, "top": 5200},
                {"text": "D0140*", "x0": 324, "x1": 390, "top": 5280},
                {"text": "-", "x0": 881, "x1": 890, "top": 5280},
                {"text": "D0150", "x0": 324, "x1": 380, "top": 5360},
                {"text": "-", "x0": 881, "x1": 890, "top": 5360},
            ]
        ]
        self.assertEqual(imagen_row_form._metlife_exam_history(no_history), "No History")
        prophy_header = [
            {"text": "Search", "x0": 312, "x1": 368, "top": 5000},
            {"text": "procedures", "x0": 374, "x1": 468, "top": 5000},
            {"text": "by", "x0": 474, "x1": 494, "top": 5000},
            {"text": "ADA", "x0": 499, "x1": 534, "top": 5000},
            {"text": "codes", "x0": 540, "x1": 590, "top": 5000},
            {"text": "Procedure", "x0": 323, "x1": 400, "top": 5100},
            {"text": "Last", "x0": 881, "x1": 914, "top": 5100},
            {"text": "Code", "x0": 323, "x1": 360, "top": 5124},
            {"text": "Service", "x0": 881, "x1": 940, "top": 5124},
            {"text": "Deductible", "x0": 1003, "x1": 1080, "top": 5112},
        ]
        self.assertEqual(
            imagen_row_form._metlife_prophy_history(
                [
                    prophy_header
                    + [
                        {"text": "D1110", "x0": 324, "x1": 380, "top": 5200},
                        {"text": "04/06/26", "x0": 881, "x1": 948, "top": 5200},
                        {"text": "NO", "x0": 1003, "x1": 1027, "top": 5200},
                        {"text": "D1120", "x0": 324, "x1": 380, "top": 5280},
                        {"text": "04/06/26", "x0": 881, "x1": 948, "top": 5280},
                        {"text": "NO", "x0": 1003, "x1": 1027, "top": 5280},
                    ]
                ]
            ),
            "Last DOS 04/06/26",
        )
        self.assertEqual(
            imagen_row_form._metlife_prophy_history(
                [
                    prophy_header
                    + [
                        {"text": "D1110", "x0": 324, "x1": 380, "top": 5200},
                        {"text": "04/06/26", "x0": 881, "x1": 948, "top": 5200},
                        {"text": "D1120", "x0": 324, "x1": 380, "top": 5280},
                        {"text": "05/05/26", "x0": 881, "x1": 948, "top": 5280},
                    ]
                ]
            ),
            "Last DOS D1110 04/06/26, Last DOS D1120 05/05/26",
        )
        self.assertEqual(
            imagen_row_form._metlife_prophy_history(
                [
                    prophy_header
                    + [
                        {"text": "D1110", "x0": 324, "x1": 380, "top": 5200},
                        {"text": "-", "x0": 881, "x1": 890, "top": 5200},
                        {"text": "D1120", "x0": 324, "x1": 380, "top": 5280},
                        {"text": "-", "x0": 881, "x1": 890, "top": 5280},
                    ]
                ]
            ),
            "No History",
        )
        self.assertEqual(
            imagen_row_form._metlife_bitewings_history(
                [
                    prophy_header
                    + [
                        {"text": "D0274", "x0": 324, "x1": 380, "top": 5200},
                        {"text": "04/06/26", "x0": 881, "x1": 948, "top": 5200},
                        {"text": "NO", "x0": 1003, "x1": 1027, "top": 5200},
                        {"text": "D0272", "x0": 324, "x1": 380, "top": 5280},
                        {"text": "04/06/26", "x0": 881, "x1": 948, "top": 5280},
                        {"text": "NO", "x0": 1003, "x1": 1027, "top": 5280},
                    ]
                ]
            ),
            "Last DOS 04/06/26",
        )
        self.assertEqual(
            imagen_row_form._metlife_bitewings_history(
                [
                    prophy_header
                    + [
                        {"text": "D0274", "x0": 324, "x1": 380, "top": 5200},
                        {"text": "04/06/26", "x0": 881, "x1": 948, "top": 5200},
                        {"text": "D0272", "x0": 324, "x1": 380, "top": 5280},
                        {"text": "06/06/26", "x0": 881, "x1": 948, "top": 5280},
                    ]
                ]
            ),
            "Last DOS D0274 04/06/26, Last DOS D0272 06/06/26",
        )
        self.assertEqual(
            imagen_row_form._metlife_bitewings_history(
                [
                    prophy_header
                    + [
                        {"text": "D0274", "x0": 324, "x1": 380, "top": 5200},
                        {"text": "-", "x0": 881, "x1": 890, "top": 5200},
                        {"text": "D0272", "x0": 324, "x1": 380, "top": 5280},
                        {"text": "-", "x0": 881, "x1": 890, "top": 5280},
                    ]
                ]
            ),
            "No History",
        )
        self.assertEqual(
            imagen_row_form._metlife_fluoride_history(
                [
                    prophy_header
                    + [
                        {"text": "D1206", "x0": 324, "x1": 380, "top": 5200},
                        {"text": "07/07/26", "x0": 881, "x1": 948, "top": 5200},
                        {"text": "D1208", "x0": 324, "x1": 380, "top": 5280},
                        {"text": "07/07/26", "x0": 881, "x1": 948, "top": 5280},
                    ]
                ]
            ),
            "Last DOS 07/07/26",
        )
        self.assertEqual(
            imagen_row_form._metlife_fluoride_history(
                [
                    prophy_header
                    + [
                        {"text": "D1206", "x0": 324, "x1": 380, "top": 5200},
                        {"text": "07/07/26", "x0": 881, "x1": 948, "top": 5200},
                        {"text": "D1208", "x0": 324, "x1": 380, "top": 5280},
                        {"text": "08/08/26", "x0": 881, "x1": 948, "top": 5280},
                    ]
                ]
            ),
            "Last DOS D1206 07/07/26, Last DOS D1208 08/08/26",
        )
        self.assertEqual(
            imagen_row_form._metlife_fluoride_history(
                [
                    prophy_header
                    + [
                        {"text": "D1206", "x0": 324, "x1": 380, "top": 5200},
                        {"text": "-", "x0": 881, "x1": 890, "top": 5200},
                        {"text": "D1208", "x0": 324, "x1": 380, "top": 5280},
                        {"text": "-", "x0": 881, "x1": 890, "top": 5280},
                    ]
                ]
            ),
            "No History",
        )
        self.assertEqual(
            imagen_row_form._metlife_pano_fmx_history(
                [
                    prophy_header
                    + [
                        {"text": "D0210", "x0": 324, "x1": 380, "top": 5200},
                        {"text": "09/09/26", "x0": 881, "x1": 948, "top": 5200},
                        {"text": "D0330", "x0": 324, "x1": 380, "top": 5280},
                        {"text": "09/09/26", "x0": 881, "x1": 948, "top": 5280},
                    ]
                ]
            ),
            "Last DOS 09/09/26",
        )
        self.assertEqual(
            imagen_row_form._metlife_pano_fmx_history(
                [
                    prophy_header
                    + [
                        {"text": "D0210", "x0": 324, "x1": 380, "top": 5200},
                        {"text": "09/09/26", "x0": 881, "x1": 948, "top": 5200},
                        {"text": "D0330", "x0": 324, "x1": 380, "top": 5280},
                        {"text": "10/10/26", "x0": 881, "x1": 948, "top": 5280},
                    ]
                ]
            ),
            "Last DOS D0210 09/09/26, Last DOS D0330 10/10/26",
        )
        self.assertEqual(
            imagen_row_form._metlife_pano_fmx_history(
                [
                    prophy_header
                    + [
                        {"text": "D0210", "x0": 324, "x1": 380, "top": 5200},
                        {"text": "-", "x0": 881, "x1": 890, "top": 5200},
                        {"text": "D0330", "x0": 324, "x1": 380, "top": 5280},
                        {"text": "-", "x0": 881, "x1": 890, "top": 5280},
                    ]
                ]
            ),
            "No History",
        )
        self.assertEqual(
            imagen_row_form._metlife_fmx_pano_limitations(pages),
            "1 TIME IN 60 MONTHS",
        )
        self.assertEqual(imagen_row_form._metlife_fmx_pano_frequency(pages), "90%")
        self.assertEqual(imagen_row_form._metlife_fmx_pano_shared_freq(pages), "No")
        self.assertEqual(
            imagen_row_form._metlife_fmx_pano_shared_freq(
                [
                    [
                        {"text": "Search", "x0": 312, "x1": 368, "top": 5000},
                        {"text": "procedures", "x0": 374, "x1": 468, "top": 5000},
                        {"text": "by", "x0": 474, "x1": 494, "top": 5000},
                        {"text": "ADA", "x0": 499, "x1": 534, "top": 5000},
                        {"text": "codes", "x0": 540, "x1": 590, "top": 5000},
                        {"text": "Procedure", "x0": 323, "x1": 400, "top": 5100},
                        {"text": "Age", "x0": 808, "x1": 838, "top": 5100},
                        {"text": "Frequency", "x0": 651, "x1": 732, "top": 5112},
                        {"text": "Limit", "x0": 736, "x1": 776, "top": 5112},
                        {"text": "Code", "x0": 323, "x1": 360, "top": 5124},
                        {"text": "1", "x0": 651, "x1": 660, "top": 5348},
                        {"text": "TIME", "x0": 664, "x1": 702, "top": 5348},
                        {"text": "IN", "x0": 706, "x1": 724, "top": 5348},
                        {"text": "36", "x0": 728, "x1": 746, "top": 5348},
                        {"text": "D0210", "x0": 324, "x1": 380, "top": 5360},
                        {"text": "MONTHS", "x0": 651, "x1": 719, "top": 5372},
                        {"text": "1", "x0": 651, "x1": 660, "top": 5428},
                        {"text": "TIME", "x0": 664, "x1": 702, "top": 5428},
                        {"text": "IN", "x0": 706, "x1": 724, "top": 5428},
                        {"text": "36", "x0": 728, "x1": 746, "top": 5428},
                        {"text": "D0330", "x0": 324, "x1": 380, "top": 5440},
                        {"text": "MONTHS", "x0": 651, "x1": 719, "top": 5452},
                    ]
                ]
            ),
            "Yes",
        )
        self.assertEqual(imagen_row_form._metlife_pas_d0220(pages), "70%")
        self.assertEqual(
            imagen_row_form._metlife_pas_d0220_limitations(pages),
            "No Limitations",
        )
        self.assertEqual(
            imagen_row_form._metlife_bitewings_limitations(pages),
            "1 TIME IN 1 CALENDAR YEAR",
        )
        self.assertEqual(imagen_row_form._metlife_bitewings(pages), "60%")
        self.assertEqual(imagen_row_form._metlife_prophy(pages), "40%")
        self.assertEqual(
            imagen_row_form._metlife_prophy_limitations(pages),
            "4 TIMES IN 1 CALENDAR YEAR",
        )
        self.assertEqual(
            imagen_row_form._metlife_fluoride_limitations(pages),
            "1 TIME IN 12 MONTHS",
        )
        self.assertEqual(imagen_row_form._metlife_fluoride(pages), "55%")
        self.assertEqual(imagen_row_form._metlife_fluoride_age_limit(pages), "0-19")
        self.assertEqual(imagen_row_form._metlife_sealants(pages), "45%")
        self.assertEqual(
            imagen_row_form._metlife_sealants_limitations(pages),
            "1 TIME IN 3 CALENDAR YEARS",
        )
        self.assertEqual(imagen_row_form._metlife_sealants_age_limit(pages), "0-16")
        self.assertEqual(
            imagen_row_form._metlife_perm_molars_only(pages),
            "PERMANENT MOLARS ONLY, EXCLUDING WISDOM TEETH",
        )
        self.assertEqual(imagen_row_form._metlife_posterior_composite(pages), "35%")
        self.assertEqual(
            imagen_row_form._metlife_posterior_composite_limitations(pages),
            "2 TIMES IN 24 MONTHS",
        )
        self.assertEqual(
            imagen_row_form._metlife_endo_d3310_limitations(pages),
            "1 TIME IN 48 MONTHS",
        )
        self.assertEqual(imagen_row_form._metlife_endo_d3310(pages), "65%")
        self.assertEqual(imagen_row_form._metlife_simple_extraction(pages), "25%")
        self.assertEqual(
            imagen_row_form._metlife_simple_extraction_limitations(pages),
            "2 TIMES IN 12 MONTHS",
        )
        self.assertEqual(
            imagen_row_form._metlife_surgical_extraction_limitations(pages),
            "3 TIMES IN 12 MONTHS",
        )
        self.assertEqual(imagen_row_form._metlife_surgical_extraction(pages), "75%")
        self.assertEqual(imagen_row_form._metlife_bone_graft(pages), "85%")
        self.assertEqual(
            imagen_row_form._metlife_bone_graft_limitations(pages),
            "1 TIME IN 84 MONTHS",
        )
        self.assertEqual(
            imagen_row_form._metlife_perio_maint_limitations(pages),
            "2 TIMES IN 3 MONTHS",
        )
        self.assertEqual(imagen_row_form._metlife_perio_maint(pages), "95%")
        self.assertEqual(imagen_row_form._metlife_srp(pages), "88%")
        self.assertEqual(
            imagen_row_form._metlife_srp_limitations(pages),
            "5 TIMES IN 12 MONTHS",
        )
        self.assertEqual(
            imagen_row_form._metlife_arestin_limitations(pages),
            "6 TIMES IN 12 MONTHS",
        )
        self.assertEqual(imagen_row_form._metlife_arestin(pages), "77%")
        self.assertEqual(imagen_row_form._metlife_fmd(pages), "62%")
        self.assertEqual(
            imagen_row_form._metlife_fmd_limitations(pages),
            "4 TIMES IN 36 MONTHS",
        )
        self.assertEqual(imagen_row_form._metlife_crown(pages), "42%")
        self.assertEqual(
            imagen_row_form._metlife_crown_limitations(pages),
            "1 TIME IN 10 YEARS",
        )
        self.assertEqual(
            imagen_row_form._metlife_buildup_limitations(pages),
            "2 TIMES IN 10 YEARS",
        )
        self.assertEqual(imagen_row_form._metlife_buildup(pages), "33%")
        self.assertEqual(imagen_row_form._metlife_denture(pages), "28%")
        self.assertEqual(
            imagen_row_form._metlife_denture_limitations(pages),
            "1 TIME IN 8 YEARS",
        )
        self.assertEqual(
            imagen_row_form._metlife_implant_limitations(pages),
            "3 TIMES IN 8 YEARS",
        )
        self.assertEqual(imagen_row_form._metlife_implant(pages), "48%")
        self.assertEqual(imagen_row_form._metlife_abutment(pages), "36%")
        self.assertEqual(
            imagen_row_form._metlife_abutment_limitations(pages),
            "4 TIMES IN 8 YEARS",
        )
        self.assertEqual(
            imagen_row_form._metlife_implant_crown_limitations(pages),
            "5 TIMES IN 8 YEARS",
        )
        self.assertEqual(imagen_row_form._metlife_implant_crown(pages), "52%")
        self.assertEqual(imagen_row_form._metlife_palliative(pages), "44%")
        self.assertEqual(
            imagen_row_form._metlife_palliative_limitations(pages),
            "6 TIMES IN 8 YEARS",
        )
        self.assertEqual(
            imagen_row_form._metlife_sedation_limitations(pages),
            "7 TIMES IN 8 YEARS",
        )
        self.assertEqual(imagen_row_form._metlife_sedation(pages), "58%")
        self.assertEqual(imagen_row_form._metlife_nitrous(pages), "64%")
        self.assertEqual(
            imagen_row_form._metlife_nitrous_limitations(pages),
            "*NOT COVERED",
        )
        self.assertEqual(
            imagen_row_form._metlife_nightguard_limitations(pages),
            "1 TIME IN 4 YEARS",
        )
        self.assertEqual(imagen_row_form._metlife_nightguard(pages), "72%")
        self.assertEqual(
            imagen_row_form._metlife_quads_allowed_one_day(pages),
            "No Restriction",
        )
        for limit, expected in (
            ("1 per quadrant every 24 months, 2 QUADS", "2 QUADS"),
            ("Once per 24 months/ 4 quads per day", "4 quads per day"),
            ("A, B, C", "B, C"),
            ("Once per 24 months,", "No Restriction"),
        ):
            row = [
                {"text": "PERIODONTAL", "x0": 317, "x1": 470, "top": 100},
                {"text": "SCALING/", "x0": 492, "x1": 580, "top": 100},
                {"text": "ROOT", "x0": 617, "x1": 670, "top": 100},
                {"text": "IN-NETWORK", "x0": 740, "x1": 860, "top": 100},
                {"text": "PLANING", "x0": 317, "x1": 400, "top": 136},
                {"text": "Frequency", "x0": 317, "x1": 390, "top": 200},
                {"text": "Limit:", "x0": 403, "x1": 445, "top": 200},
            ]
            x = 451
            for part in limit.split(" "):
                row.append({"text": part, "x0": x, "x1": x + 10, "top": 200})
                x += 14
            with self.subTest(limit=limit):
                self.assertEqual(
                    imagen_row_form._metlife_quads_allowed_one_day([row]),
                    expected,
                )
        self.assertEqual(imagen_row_form._metlife_annual_max_amount(pages), "$1000.00")
        self.assertEqual(
            imagen_row_form._metlife_annual_max_remaining(pages),
            "$661.00",
        )
        self.assertEqual(
            imagen_row_form._metlife_ortho_lifetime_max(pages),
            "$2500.00",
        )
        self.assertEqual(
            imagen_row_form._metlife_ortho_ltm_remaining(pages),
            "$1800.00",
        )
        self.assertEqual(
            imagen_row_form._metlife_max_applies_to_preventative(pages),
            "Yes",
        )
        self.assertEqual(
            imagen_row_form._metlife_max_applies_to_preventative(
                [
                    [
                        {"text": "Benefit", "x0": 292, "x1": 397, "top": 1042},
                        {"text": "Maximums", "x0": 405, "x1": 566, "top": 1042},
                        {"text": "Annual", "x0": 317, "x1": 382, "top": 1138},
                        {"text": "Lifetime", "x0": 945, "x1": 1020, "top": 1138},
                        {"text": "for", "x0": 317, "x1": 336, "top": 1180},
                        {"text": "Diagnostic,", "x0": 340, "x1": 413, "top": 1180},
                        {"text": "Restorative,", "x0": 417, "x1": 490, "top": 1180},
                    ]
                ]
            ),
            "No",
        )
        self.assertEqual(imagen_row_form._metlife_preventative(pages), "100%")
        self.assertEqual(imagen_row_form._metlife_basic(pages), "50%-80%")
        self.assertEqual(imagen_row_form._metlife_major(pages), "50%")
        self.assertEqual(imagen_row_form._metlife_endo(pages), "80%")
        self.assertEqual(imagen_row_form._metlife_perio(pages), "80%-100%")
        self.assertEqual(
            imagen_row_form._metlife_oral_surgery(pages),
            "50%-80%",
        )
        self.assertEqual(imagen_row_form._metlife_orthodontics(pages), "55%")
        self.assertEqual(imagen_row_form._metlife_ortho_deductible(pages), "Yes")
        self.assertEqual(imagen_row_form._metlife_network(pages), "in")
        out = imagen_row_form.METLIFE_NETWORK_OUT
        self.assertEqual(imagen_row_form._metlife_preventative(pages, out), "80%")
        self.assertEqual(imagen_row_form._metlife_basic(pages, out), "40%-60%")
        self.assertEqual(imagen_row_form._metlife_major(pages, out), "40%")
        self.assertEqual(imagen_row_form._metlife_endo(pages, out), "60%")
        self.assertEqual(imagen_row_form._metlife_perio(pages, out), "40%-90%")
        self.assertEqual(imagen_row_form._metlife_oral_surgery(pages, out), "40%-70%")
        self.assertEqual(imagen_row_form._metlife_orthodontics(pages, out), "35%")
        self.assertEqual(imagen_row_form._metlife_ortho_deductible(pages, out), "No")
        out_pages = [
            [
                dict(word, text="Out-of-Network")
                if word.get("text") == "In-Network" and word.get("top") == 990
                else word
                for word in pages[0]
            ]
        ]
        self.assertEqual(
            imagen_row_form._metlife_provider_network_status(out_pages),
            "Out-of-Network",
        )
        self.assertEqual(imagen_row_form._metlife_network(out_pages), "out")
        self.assertEqual(
            imagen_row_form._metlife_ortho_age_limits(
                [
                    [
                        {"text": "Plan", "x0": 292, "x1": 355, "top": 3504},
                        {"text": "Provisions", "x0": 363, "x1": 513, "top": 3504},
                        {"text": "Maximum", "x0": 325, "x1": 410, "top": 3907},
                        {"text": "child", "x0": 419, "x1": 460, "top": 3907},
                        {"text": "age", "x0": 466, "x1": 500, "top": 3907},
                        {"text": "Maximum", "x0": 626, "x1": 710, "top": 3907},
                        {"text": "age", "x0": 716, "x1": 746, "top": 3907},
                        {"text": "for", "x0": 752, "x1": 776, "top": 3907},
                        {"text": "non-orthodontic", "x0": 781, "x1": 920, "top": 3907},
                        {"text": "child:", "x0": 1041, "x1": 1085, "top": 3907},
                        {"text": "26,", "x0": 1090, "x1": 1115, "top": 3907},
                        {"text": "Maximum", "x0": 325, "x1": 410, "top": 4453},
                        {"text": "age", "x0": 419, "x1": 450, "top": 4453},
                        {"text": "for", "x0": 456, "x1": 490, "top": 4453},
                        {"text": "Child:", "x0": 626, "x1": 672, "top": 4453},
                        {"text": "19,", "x0": 678, "x1": 702, "top": 4453},
                        {"text": "End", "x0": 708, "x1": 740, "top": 4453},
                        {"text": "Of", "x0": 745, "x1": 765, "top": 4453},
                        {"text": "Month", "x0": 770, "x1": 820, "top": 4453},
                        {"text": "orthodontics", "x0": 325, "x1": 430, "top": 4480},
                        {"text": "Student:", "x0": 626, "x1": 696, "top": 4480},
                        {"text": "19,", "x0": 702, "x1": 726, "top": 4480},
                        {"text": "End", "x0": 732, "x1": 764, "top": 4480},
                        {"text": "Of", "x0": 769, "x1": 789, "top": 4480},
                        {"text": "Month", "x0": 794, "x1": 844, "top": 4480},
                        {"text": "Employee:", "x0": 626, "x1": 710, "top": 4507},
                        {"text": "Not", "x0": 718, "x1": 748, "top": 4507},
                        {"text": "Covered", "x0": 754, "x1": 820, "top": 4507},
                        {"text": "Spouse:", "x0": 626, "x1": 690, "top": 4534},
                        {"text": "Not", "x0": 697, "x1": 727, "top": 4534},
                        {"text": "Covered", "x0": 733, "x1": 800, "top": 4534},
                        {"text": "Ortho", "x0": 325, "x1": 375, "top": 4585},
                        {"text": "payment", "x0": 382, "x1": 455, "top": 4585},
                        {"text": "method", "x0": 465, "x1": 530, "top": 4585},
                        {"text": "Monthly", "x0": 626, "x1": 695, "top": 4585},
                    ]
                ]
            ),
            "Child: 19, End Of Month Student: 19, End Of Month "
            "Employee: Not Covered Spouse: Not Covered",
        )
        self.assertEqual(
            imagen_row_form._metlife_individual_deductible(pages),
            "$50.00",
        )
        self.assertEqual(
            imagen_row_form._metlife_individual_deductible_remaining(pages),
            "$25.00",
        )
        self.assertEqual(imagen_row_form._metlife_family_deductible(pages), "$150.00")
        self.assertEqual(
            imagen_row_form._metlife_family_deductible_remaining(pages),
            "$100.00",
        )
        self.assertEqual(
            imagen_row_form._metlife_deductible_applies_to(pages),
            "No deductible applies",
        )
        self.assertEqual(
            imagen_row_form._metlife_deductible_applies_to(
                [
                    [
                        {"text": "*", "x0": 296, "x1": 304, "top": 1284},
                        {"text": "Above", "x0": 308, "x1": 350, "top": 1284},
                        {"text": "Annual", "x0": 292, "x1": 366, "top": 1413},
                        {"text": "Deductible", "x0": 373, "x1": 489, "top": 1413},
                        {"text": "Individual", "x0": 317, "x1": 407, "top": 1473},
                        {"text": "*Applies", "x0": 292, "x1": 350, "top": 1613},
                        {"text": "to", "x0": 354, "x1": 370, "top": 1613},
                        {"text": "Basic", "x0": 374, "x1": 410, "top": 1613},
                        {"text": "wrapped", "x0": 292, "x1": 350, "top": 1635},
                        {"text": "*", "x0": 292, "x1": 300, "top": 1660},
                        {"text": "Second", "x0": 304, "x1": 350, "top": 1660},
                    ]
                ]
            ),
            "Applies to Basic",
        )

    def test_metlife_upload_fills_the_mailing_address(self):
        from reportlab.lib.pagesizes import letter
        from reportlab.pdfgen import canvas

        buffer = io.BytesIO()
        page = canvas.Canvas(buffer, pagesize=letter)
        page.drawString(72, 700, "We’re here to help")
        page.drawString(
            72,
            660,
            "Fax to: 1-859-389-6505 | Phone: 1-877-MET-DDS9 (1-877-638-3379)",
        )
        page.drawString(
            72,
            640,
            "Mail Claims to: MetLife Dental Claims, P.O. Box 981282, El Paso TX, 79998",
        )
        page.save()
        response = self.client.post(
            "/imagen-row/extract-pdf",
            data={
                "pdf_source": "metlife",
                "patient_name": "Keep Me",
                "pms_payer": "Aetna",
                "pdf": (io.BytesIO(buffer.getvalue()), "Keep Me - Aetna.pdf"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(response.status_code, 200)
        payload = response.get_json()
        self.assertEqual(payload["values"]["patient_name"], "Keep Me")
        self.assertEqual(
            payload["values"]["insurance_mailing_address"],
            "P.O. Box 981282, El Paso TX, 79998",
        )
        self.assertEqual(payload["values"]["payer_id"], "65978")
        self.assertEqual(
            payload["values"]["insurance_company_phone"],
            "MetLife, 1-877-638-3379",
        )
        self.assertIn("Insurance Mailing Address", payload["updated"])
        self.assertIn("Insurance Company/Phone #", payload["updated"])
        self.assertIn("Payer ID #", payload["updated"])

    def test_extract_pdf_rejects_a_different_patient_file(self):
        response = self.client.post(
            "/imagen-row/extract-pdf",
            data={
                "patient_name": "Dobis, William",
                "pms_payer": "UCCI",
                "pdf": (io.BytesIO(b"not-read"), "Other, Patient - UCCI.pdf"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(response.status_code, 400)
        self.assertIn(
            "Dobis, William - UCCI.pdf",
            response.get_json()["error"],
        )

    def test_age_limit_on_fluoride_uses_age_limitation_max(self):
        pages = [
            [
                {"text": "Category", "x0": 20, "x1": 55, "top": 353},
                {"text": "Ded.", "x0": 176, "x1": 194, "top": 353},
                {"text": "Waived", "x0": 196, "x1": 224, "top": 353},
                {"text": "Frequency", "x0": 284, "x1": 330, "top": 353},
                {"text": "Age", "x0": 375, "x1": 390, "top": 353},
                {"text": "Limitation", "x0": 393, "x1": 431, "top": 353},
                {"text": "Age", "x0": 448, "x1": 463, "top": 353},
                {"text": "Limitation", "x0": 465, "x1": 503, "top": 353},
                {"text": "Waiting", "x0": 536, "x1": 565, "top": 353},
                {"text": "(Min)", "x0": 412, "x1": 431, "top": 362},
                {"text": "(Max)", "x0": 482, "x1": 503, "top": 362},
                {"text": "Preventive", "x0": 20, "x1": 58, "top": 487},
                {"text": "YES", "x0": 176, "x1": 192, "top": 487},
                {"text": "0", "x0": 424, "x1": 429, "top": 487},
                {"text": "99", "x0": 497, "x1": 505, "top": 487},
                {"text": "Preventive:", "x0": 20, "x1": 60, "top": 509},
                {"text": "Fluoride", "x0": 62, "x1": 95, "top": 509},
                {"text": "YES", "x0": 176, "x1": 192, "top": 509},
                {"text": "0", "x0": 424, "x1": 429, "top": 509},
                {"text": "18", "x0": 497, "x1": 505, "top": 509},
                {"text": "Preventive:", "x0": 20, "x1": 60, "top": 531},
                {"text": "Sealant", "x0": 62, "x1": 95, "top": 531},
                {"text": "YES", "x0": 176, "x1": 192, "top": 531},
                {"text": "0", "x0": 424, "x1": 429, "top": 531},
                {"text": "14", "x0": 497, "x1": 505, "top": 531},
                {"text": "Orthodontics", "x0": 20, "x1": 70, "top": 553},
                {"text": "YES", "x0": 176, "x1": 192, "top": 553},
                {"text": "5", "x0": 424, "x1": 429, "top": 553},
                {"text": "19", "x0": 497, "x1": 505, "top": 553},
                {"text": "Orthodontics:", "x0": 20, "x1": 70, "top": 575},
                {"text": "Child", "x0": 72, "x1": 95, "top": 575},
                {"text": "YES", "x0": 176, "x1": 192, "top": 575},
                {"text": "0", "x0": 424, "x1": 429, "top": 575},
                {"text": "26", "x0": 497, "x1": 505, "top": 575},
            ]
        ]
        self.assertEqual(
            imagen_row_form._age_limitation_max_for_category(
                pages, "Preventive: Fluoride"
            ),
            "18",
        )
        self.assertEqual(
            imagen_row_form._age_limitation_max_for_category(pages, "Preventive"),
            "99",
        )
        self.assertEqual(
            imagen_row_form._age_limitation_max_for_category(
                pages, "Preventive: Sealant"
            ),
            "14",
        )
        self.assertEqual(
            imagen_row_form._age_limitation_max_for_category(pages, "Orthodontics"),
            "19",
        )
        self.assertEqual(
            imagen_row_form._age_limitation_max_for_category(
                pages, "Orthodontics: Child"
            ),
            "26",
        )
        self.assertEqual(imagen_row_form._display_age_limit("0"), "No Age Limit")
        self.assertEqual(
            imagen_row_form._display_age_limit("0", "Not Covered"), "Not Covered"
        )
        self.assertEqual(imagen_row_form._display_age_limit("18"), "18")
        self.assertEqual(
            imagen_row_form._age_limit_with_coverage("0", "80"), "No Age Limit"
        )
        self.assertEqual(
            imagen_row_form._age_limit_with_coverage("0", "0"), "Not Covered"
        )
        self.assertEqual(
            imagen_row_form._age_limit_with_coverage("0", ""), "Not Covered"
        )
        pdf_bytes = imagen_row_form.build_output_pdf_bytes(
            {
                "age_limit_fluoride": "0",
                "fluoride_d1206": "80",
                "age_limit_sealants": "0",
                "sealants_d1351": "0",
                "ortho_age_limits": "0",
            }
        )
        text = imagen_row_form.extract_text_from_pdf_bytes(pdf_bytes)
        fluoride_at = text.index("Age Limit on Fluoride?")
        sealant_row = text.index("Sealants (D1351)")
        self.assertIn("No Age Limit", text[fluoride_at:sealant_row])
        self.assertNotIn("Not Covered", text[fluoride_at:sealant_row])
        self.assertIn("Age Limit on Sealants Not Covered", text.replace("\n", " "))


def _layout_words(lines, char_width=6.0):
    """Words for (x0, top, text) lines, one word per space, widths estimated."""
    words = []
    for x0, top, text in lines:
        x = float(x0)
        for token in text.split():
            width = len(token) * char_width
            words.append({"text": token, "x0": x, "x1": x + width, "top": top})
            x += width + char_width
    return words


class MetLifeSealantFrequencyTest(unittest.TestCase):
    def test_months_period_in_wrapped_detail_block(self):
        # Wide print: network columns sit between the wrapped lines.
        text = "\n".join(
            [
                "Show Procedures",
                "SEALANTS IN-NETWORK OUT-OF-NETWORK",
                "PREVENTIVE MetLife pays 100% MetLife pays 100%",
                "Patient pays 0% Patient pays 0%",
                "Frequency Limit: 1 TIME IN 60 MONTHS,",
                "PERMANENT MOLARS ONLY, EXCLUDING",
                "Deductible NO Deductible NO",
                "WISDOM TEETH",
                "Age Limit: 19",
            ]
        )
        self.assertEqual(
            imagen_row_form._metlife_sealants_limitations([], text),
            "1 TIME IN 60 MONTHS",
        )
        self.assertEqual(
            imagen_row_form._metlife_perm_molars_only([], text),
            "PERMANENT MOLARS ONLY, EXCLUDING WISDOM TEETH",
        )

    def test_fiscal_years_on_one_line(self):
        text = "\n".join(
            [
                "SEALANTS",
                "PREVENTIVE",
                "Frequency Limit: 1 TIME IN 3 FISCAL YEARS, PERMANENT MOLARS ONLY, "
                "EXCLUDING WISDOM TEETH",
                "Age Limit: 16",
            ]
        )
        self.assertEqual(
            imagen_row_form._metlife_sealants_limitations([], text),
            "1 TIME IN 3 FISCAL YEARS",
        )
        self.assertEqual(
            imagen_row_form._metlife_perm_molars_only([], text),
            "PERMANENT MOLARS ONLY, EXCLUDING WISDOM TEETH",
        )


class MetLifeMailingAddressTest(unittest.TestCase):
    def test_address_ends_at_zip_when_ocr_merges_next_column(self):
        text = (
            "Fax to: 1-859-389-6505 | Phone: 1-877-MET-DDS9 (1-877-638-3379)\n"
            "Mail Claims to: MetLife Dental Claims, P.O. Box 981282, El Paso TX, "
            "79998 Customer service hours: Monday - Friday 08:00 a.m. to 11:00 p.m. EST."
        )
        self.assertEqual(
            imagen_row_form._metlife_mailing_address(text),
            "P.O. Box 981282, El Paso TX, 79998",
        )

    def test_no_ocr_when_every_page_has_text(self):
        # No image-only pages: OCR is skipped without opening the PDF.
        self.assertEqual(
            imagen_row_form._ocr_image_only_pages_text(b"not a pdf", [[{"text": "x"}]]),
            "",
        )


class MetLifeProvisionLayoutsTest(unittest.TestCase):
    """Plan Provisions in MetLife prints of different widths (Oldham samples)."""

    def test_narrow_print_with_keys_wrapped_over_lines(self):
        # Key column at 59, value column at 179. Keys wrap onto two or three
        # lines and the bicuspid answer is at the top of the next page.
        page_one = _layout_words(
            [
                (34, 25, "Plan Provisions"),
                (59, 245, "Basis of"),
                (179, 245, "This plan pays benefits based on the service at"),
                (59, 265, "payment"),
                (179, 265, "Completion date"),
                (59, 303, "Alternate"),
                (179, 303, "This plan provides the alternate benefit of an amalgam"),
                (59, 323, "Benefits"),
                (179, 323, "filling for composite fillings performed on molar teeth:"),
                (179, 343, "No"),
                (179, 363, "This plan provides the alternate benefit of a full cast"),
                (179, 383, "restoration for porcelain or veneer crowns on bicuspid"),
            ]
        )
        page_two = _layout_words(
            [
                (179, 34, "teeth: Yes"),
                (59, 72, "Anesthesia"),
                (179, 72, "Benefits for Anesthesia are based on medical necessity"),
                (59, 110, "Maximum age"),
                (179, 110, "Child: 26, End Of Month"),
                (59, 130, "for"),
                (179, 130, "Student: 26, End Of Month"),
                (59, 150, "orthodontics"),
                (179, 150, "Employee: Not Covered"),
                (179, 170, "Spouse: Not Covered"),
                (59, 208, "Ortho"),
                (179, 208, "Monthly Repetitive"),
                (59, 246, "Cleanings and"),
                (179, 246, "This plan combines the frequency limitation for"),
                (59, 266, "Periodontal"),
                (179, 266, "cleanings and periodontal maintenance visits. The"),
                (59, 286, "Maintenance"),
                (179, 286, "combined limit is 4"),
                (180, 306, "Cindy M Oldham XXXXXXX8265 Search Again"),
            ]
        )
        pages = [page_one, page_two]
        self.assertEqual(imagen_row_form._metlife_fillings_downgrade(pages), "No")
        self.assertEqual(imagen_row_form._metlife_crowns_downgrade(pages), "Yes")
        self.assertEqual(
            imagen_row_form._metlife_ortho_age_limits(pages),
            "Child: 26, End Of Month Student: 26, End Of Month "
            "Employee: Not Covered Spouse: Not Covered",
        )
        self.assertEqual(
            imagen_row_form._metlife_d4910_combined(pages),
            "This plan combines the frequency limitation for cleanings and "
            "periodontal maintenance visits. The combined limit is 4",
        )

    def test_basis_of_payment_on_page_after_heading(self):
        # "Plan Provisions" is the last line of one page; entries start the next.
        page_one = _layout_words(
            [
                (40, 405, "Plan Provisions"),
                (24, 589, "https://dentalprovider.metlife.com/eligibility/plandetails 5/7"),
            ]
        )
        page_two = _layout_words(
            [
                (24, 16, "12/11/26, 5:09 PM MetDental"),
                (65, 43, "Coverage is selected for"),
                (231, 43, "Employee, spouse and children"),
                (65, 81, "Benefit Period"),
                (231, 81, "FISCAL YEAR"),
                (231, 101, "Start Date: 07/01/2026"),
                (231, 121, "End Date: 06/30/2027"),
                (65, 159, "Basis of payment"),
                (231, 159, "This plan pays benefits based on the service at"),
                (231, 179, "Seat date"),
                (65, 217, "Waiting Period"),
                (231, 217, "Basic and Preventive Care: No waiting period"),
                (231, 237, "Major: No waiting period"),
            ]
        )
        self.assertEqual(
            imagen_row_form._metlife_paid_at_prep_or_seat([page_one, page_two]),
            "This plan pays benefits based on the service at Seat date",
        )

    def test_block_on_page_after_heading_with_print_footer(self):
        # Wide print: value column at 387, but the heading is on one page and
        # the entries on the next, separated by the browser print footer.
        page_one = _layout_words(
            [
                (137, 430, "Plan Provisions"),
                (162, 694, "Waiting"),
                (387, 694, "Major: No waiting period"),
                (162, 732, "Maximum child age"),
                (387, 732, "Maximum age for non-orthodontic services for a child: 26"),
                (24, 769, "https://dentalprovider.metlife.com/eligibility/plandetails"),
            ]
        )
        page_two = _layout_words(
            [
                (24, 16, "12/12/26, 12:08 AM MetDental"),
                (162, 43, "Alternate Benefits"),
                (387, 43, "This plan provides the alternate benefit of an amalgam filling for composite fillings performed on molar"),
                (387, 63, "teeth: Yes"),
                (387, 83, "This plan provides the alternate benefit of a full cast restoration for porcelain or veneer crowns on bicuspid"),
                (387, 103, "teeth: No"),
                (162, 141, "Maximum age for"),
                (387, 141, "Child: 26, End Of Month"),
                (162, 161, "orthodontics"),
                (387, 161, "Student: 26, End Of Month"),
                (387, 181, "Spouse: Not Covered"),
                (162, 219, "Cleanings and Periodontal"),
                (387, 219, "This plan combines the frequency limitation"),
                (162, 239, "Maintenance"),
                (387, 239, "combined limit is 4"),
            ]
        )
        pages = [page_one, page_two]
        self.assertEqual(imagen_row_form._metlife_fillings_downgrade(pages), "Yes")
        self.assertEqual(imagen_row_form._metlife_crowns_downgrade(pages), "No")
        self.assertEqual(
            imagen_row_form._metlife_ortho_age_limits(pages),
            "Child: 26, End Of Month Student: 26, End Of Month Spouse: Not Covered",
        )
        self.assertEqual(
            imagen_row_form._metlife_d4910_combined(pages),
            "This plan combines the frequency limitation combined limit is 4",
        )


def _ada_row(code, limit, level, top):
    """One ADA code table row: code, frequency limit, benefit level."""
    row = [{"text": code, "x0": 48, "x1": 90, "top": top}]
    x = 390
    for part in limit.split(" "):
        row.append({"text": part, "x0": x, "x1": x + 10, "top": top})
        x += 14
    row.append({"text": "NO", "x0": 861, "x1": 880, "top": top})
    row.append({"text": level, "x0": 965, "x1": 1000, "top": top})
    row.append({"text": "0%", "x0": 1090, "x1": 1110, "top": top})
    return row


class MetLifeCollapsedCoveredServicesTest(unittest.TestCase):
    """Printouts where Covered Services is collapsed and only the ADA table shows."""

    def _pages(self):
        words = [
            {"text": "Search", "x0": 36, "x1": 90, "top": 1167},
            {"text": "procedures", "x0": 97, "x1": 190, "top": 1167},
            {"text": "by", "x0": 198, "x1": 215, "top": 1167},
            {"text": "ADA", "x0": 223, "x1": 255, "top": 1167},
            {"text": "codes", "x0": 263, "x1": 300, "top": 1167},
            {"text": "Procedure", "x0": 47, "x1": 120, "top": 1434},
            {"text": "Benefit", "x0": 965, "x1": 1020, "top": 1434},
            {"text": "Description", "x0": 162, "x1": 250, "top": 1446},
            {"text": "Frequency", "x0": 390, "x1": 470, "top": 1446},
            {"text": "Limit", "x0": 475, "x1": 510, "top": 1446},
            {"text": "Deductible", "x0": 861, "x1": 940, "top": 1446},
            {"text": "Code", "x0": 47, "x1": 90, "top": 1458},
            {"text": "Level", "x0": 965, "x1": 1010, "top": 1458},
        ]
        rows = [
            ("D1110", "2 TIMES IN 1 CALENDAR YEAR", "100%"),
            ("D1351", "ONCE PER LIFETIME, PERMANENT MOLARS ONLY", "100%"),
            ("D2140", "No Limitations", "60%"),
            ("D3310", "No Limitations", "65%"),
            ("D4341", "1 TIME IN 24 MONTHS", "70%"),
            ("D5110", "1 TIME IN 7 CALENDAR YEARS", "30%"),
            ("D7140", "No Limitations", "75%"),
        ]
        for index, (code, limit, level) in enumerate(rows):
            words.extend(_ada_row(code, limit, level, 1535 + index * 80))
        return [words]

    def test_category_percentages_fall_back_to_ada_codes(self):
        pages = self._pages()
        self.assertEqual(imagen_row_form._metlife_preventative(pages), "")
        for key, expected in (
            ("preventative", "100%"),
            ("basic", "60%"),
            ("major", "30%"),
            ("endo", "65%"),
            ("perio", "70%"),
            ("oral_surgery", "75%"),
        ):
            code = imagen_row_form.METLIFE_CATEGORY_FALLBACK_CODES[key]
            with self.subTest(key=key):
                self.assertEqual(
                    imagen_row_form._metlife_ada_benefit_level(pages, code),
                    expected,
                )

    def test_quads_fall_back_to_d4341_frequency(self):
        self.assertEqual(
            imagen_row_form._metlife_quads_allowed_one_day(self._pages()),
            "No Restriction",
        )

    def test_once_per_lifetime_splits_perm_molars(self):
        pages = self._pages()
        self.assertEqual(
            imagen_row_form._metlife_sealants_limitations(pages),
            "ONCE PER LIFETIME",
        )
        self.assertEqual(
            imagen_row_form._metlife_perm_molars_only(pages),
            "PERMANENT MOLARS ONLY",
        )

    def test_d4910_value_column_close_to_key(self):
        pages = [
            [
                {"text": "Plan", "x0": 16, "x1": 80, "top": 1688},
                {"text": "Provisions", "x0": 87, "x1": 200, "top": 1688},
                {"text": "Cleanings", "x0": 49, "x1": 134, "top": 2793},
                {"text": "and", "x0": 140, "x1": 172, "top": 2793},
                {"text": "Periodontal", "x0": 178, "x1": 280, "top": 2793},
                {"text": "This", "x0": 349, "x1": 383, "top": 2793},
                {"text": "plan", "x0": 388, "x1": 425, "top": 2793},
                {"text": "combines", "x0": 430, "x1": 512, "top": 2793},
                {"text": "the", "x0": 517, "x1": 544, "top": 2793},
                {"text": "frequency", "x0": 549, "x1": 633, "top": 2793},
                {"text": "limitation.", "x0": 638, "x1": 720, "top": 2793},
                {"text": "The", "x0": 725, "x1": 755, "top": 2793},
                {"text": "Maintenance", "x0": 49, "x1": 150, "top": 2820},
                {"text": "combined", "x0": 349, "x1": 432, "top": 2820},
                {"text": "limit", "x0": 438, "x1": 475, "top": 2820},
                {"text": "is", "x0": 480, "x1": 493, "top": 2820},
                {"text": "4", "x0": 498, "x1": 508, "top": 2820},
            ]
        ]
        self.assertEqual(
            imagen_row_form._metlife_d4910_combined(pages),
            "This plan combines the frequency limitation. The combined limit is 4",
        )


class DenticonWrappedGroupNumberTest(unittest.TestCase):
    def _label_row(self, value):
        return [
            {"text": "Plan", "x0": 24, "x1": 41, "top": 61.8},
            {"text": "ID", "x0": 43, "x1": 51, "top": 61.8},
            {"text": "4731", "x0": 91, "x1": 109, "top": 61.8},
            {"text": "Group", "x0": 165, "x1": 189, "top": 61.8},
            {"text": "No", "x0": 191, "x1": 202, "top": 61.8},
            {"text": value, "x0": 231, "x1": 297, "top": 61.8},
            {"text": "Dental/Medical", "x0": 309, "x1": 365, "top": 61.8},
            {"text": "Dental", "x0": 376, "x1": 400, "top": 61.8},
        ]

    def test_value_wrapped_after_hyphen_is_joined(self):
        words = self._label_row("90198-000-00000-") + [
            {"text": "00001", "x0": 231, "x1": 254, "top": 71.4},
            {"text": "Carrier", "x0": 24, "x1": 50, "top": 88.4},
        ]
        self.assertEqual(
            imagen_row_form._group_no_wrapped_from_words([words]),
            "90198-000-00000-00001",
        )

    def test_next_labeled_row_is_not_joined(self):
        words = self._label_row("274651") + [
            {"text": "Provider", "x0": 24, "x1": 70, "top": 74},
            {"text": "Out-of-Network", "x0": 231, "x1": 300, "top": 74},
        ]
        self.assertEqual(imagen_row_form._group_no_wrapped_from_words([words]), "")

    def test_single_line_value_is_left_to_usual_readers(self):
        words = self._label_row("274651") + [
            {"text": "Carrier", "x0": 24, "x1": 50, "top": 88.4},
        ]
        self.assertEqual(imagen_row_form._group_no_wrapped_from_words([words]), "")


class MetLifePlanWithoutValuesTest(unittest.TestCase):
    def test_no_deductible_and_ortho_not_covered_fill_fields(self):
        text = (
            "Individual Family\n"
            "There is no deductible for There is no deductible for\n"
            "Orthodontic Coverage Orthodontics is not covered under this plan\n"
        )
        found = {"annual_max_amount": "$1500.00"}
        imagen_row_form._metlife_fill_plan_without(text, found)
        for key in (
            "individual_deductible",
            "individual_deductible_met",
            "family_deductible",
            "family_deductible_met",
        ):
            self.assertEqual(found[key], "$0.00")
        for key in ("orthodontics_coverage", "ortho_age_limits", "ortho_lifetime_max",
                    "ortho_ltm_remaining", "ortho_deductible"):
            self.assertEqual(found[key], "Not Covered")
        self.assertEqual(found["annual_max_amount"], "$1500.00")

    def test_values_read_from_pdf_are_kept(self):
        found = {"individual_deductible": "$50.00", "ortho_lifetime_max": "$1000.00"}
        imagen_row_form._metlife_fill_plan_without(
            "There is no deductible\nOrthodontics is not covered", found
        )
        self.assertEqual(found["individual_deductible"], "$50.00")
        self.assertEqual(found["ortho_lifetime_max"], "$1000.00")

    def test_ortho_from_the_ada_code_row(self):
        row = imagen_row_form._metlife_ada_ortho_row
        self.assertEqual(row("ORTHO -\nD8080 No Limitations 0-26 NO 50% 50%\n"), ("50%", "No"))
        self.assertEqual(row("D8080 ORTHO - 0-99 YES 60% 40%"), ("60%", "Yes"))
        self.assertEqual(row("D8080 No Limitations 0-19 NO $0.00 50% 50%"), ("50%", "No"))
        self.assertEqual(row("D8080 *NOT COVERED 0.00\nD9110 No Limitations 0-99 NO 80% 20%"), ("", ""))
        self.assertEqual(row("Procedure Code(s) D8080, D8090"), ("", ""))

    def test_plan_with_deductible_and_ortho_is_left_alone(self):
        found = {}
        imagen_row_form._metlife_fill_plan_without(
            "This annual deductible must be met each plan year.\n"
            "* No deductible applies for Diagnostic & Preventive services\n"
            "Orthodontics is covered under this plan",
            found,
        )
        self.assertEqual(found, {})


class MetLifeAdaThreeLineHeaderTest(unittest.TestCase):
    def test_frequency_limit_with_limit_24pt_below_frequency(self):
        # Sample layout: a Network Fee column makes the header three lines,
        # so "Limit" sits 24pt under "Frequency".
        words = [
            {"text": t, "x0": x, "x1": x + w, "top": top}
            for x, w, top, t in [
                (192, 60, 1167, "Search"), (254, 90, 1167, "procedures"),
                (354, 20, 1167, "by"), (379, 35, 1167, "ADA"), (420, 40, 1167, "codes"),
                (203, 80, 1434, "Procedure"), (538, 75, 1434, "Frequency"),
                (678, 30, 1434, "Age"), (982, 60, 1434, "Network"),
                (1115, 60, 1434, "Benefit"),
                (322, 90, 1446, "Description"), (877, 85, 1446, "Deductible"),
                (203, 40, 1458, "Code"), (538, 35, 1458, "Limit"),
                (678, 35, 1458, "Limit"), (982, 30, 1458, "Fee"), (1115, 40, 1458, "Level"),
                (322, 140, 1763, "INTRAORAL-SERIES"), (538, 10, 1763, "1"),
                (552, 35, 1763, "TIME"), (594, 15, 1763, "IN"), (615, 20, 1763, "60"),
                (204, 50, 1775, "D0210"), (678, 35, 1775, "0-99"),
                (1115, 35, 1775, "80%"),
                (322, 100, 1787, "RADIOGRAPHS"), (538, 60, 1787, "MONTHS"),
                (322, 90, 1843, "PANORAMIC"), (538, 10, 1843, "1"),
                (552, 35, 1843, "TIME"), (594, 15, 1843, "IN"), (615, 20, 1843, "60"),
                (204, 50, 1855, "D0330"), (678, 35, 1855, "0-99"),
                (1115, 35, 1855, "80%"),
                (322, 120, 1867, "RADIOGRAPHIC"), (538, 60, 1867, "MONTHS"),
            ]
        ]
        self.assertEqual(
            imagen_row_form._metlife_ada_frequency_limit([words], "D0210"),
            "1 TIME IN 60 MONTHS",
        )
        self.assertEqual(
            imagen_row_form._metlife_fmx_pano_shared_freq([words]), "Yes"
        )


class MetLifeLargeScaleOrthoAgeTest(unittest.TestCase):
    def test_ortho_age_when_value_column_starts_left_of_580(self):
        # Large-scale print: keys at x=205, values at x=506.
        words = [
            {"text": text, "x0": x0, "x1": x0 + width, "top": top, "bottom": top + 14}
            for x0, width, top, text in [
                (205, 80, 4000, "Plan"), (290, 90, 4000, "Provisions"),
                (205, 85, 4322, "Maximum"), (299, 30, 4322, "age"),
                (336, 25, 4322, "for"), (506, 45, 4322, "Child:"),
                (558, 25, 4322, "26,"), (588, 30, 4322, "End"),
                (625, 20, 4322, "Of"), (650, 50, 4322, "Month"),
                (205, 110, 4349, "orthodontics"), (506, 70, 4349, "Student:"),
                (582, 25, 4349, "26,"), (612, 30, 4349, "End"),
                (649, 20, 4349, "Of"), (674, 50, 4349, "Month"),
                (506, 85, 4376, "Employee:"), (598, 25, 4376, "No"),
                (627, 30, 4376, "age"), (663, 35, 4376, "limit"),
                (205, 50, 4454, "Ortho"), (262, 75, 4454, "payment"),
                (345, 60, 4454, "method"), (506, 70, 4454, "Monthly"),
            ]
        ]
        self.assertEqual(
            imagen_row_form._metlife_ortho_age_limits([words]),
            "Child: 26, End Of Month Student: 26, End Of Month Employee: No age limit",
        )



class DdToolkitOutOfOrderPagesTest(unittest.TestCase):
    # Page 1 of the Benefit Breakdown printout, then the Member Details
    # printout, then printout pages 2+ (no "Benefit Breakdown" heading).
    TEXT = (
        "Benefit Breakdown\n"
        "Diagnostic % Waiting Period Met Date\n"
        "D0120 Oral Exam 100% N/A\n"
        "* Oral examinations are payable twice per calendar year.\n"
        "mbb_2026_DOT Page 1\n"
        "All Family Members Member Alternate ID: 905534954\n"
        "Routine Procedures PRINT SECTION\n"
        "Patient Name: LEVI RUSSELL Client/Sub-Client#: 3644-0001 Relationship: DEPENDENT\n"
        "All OtherR adiographs\n"
        "00210 Xrays 100% NIA\n"
        "• Full mouth x-rays or a panorex are payable once in a five-year period.\n"
        "MinorR estorative\n"
        "02391 Resin 80% NIA\n"
        "• Posterior composite resin restorations are covered services.\n"
        "Prosthodontics\n"
        "05110 Denture 50% NIA\n"
        "• Payment will be made to replace a tooth that has been missing prior to coverage.\n"
        "• Bridgework is limited to once in a five year period.\n"
        "• Full and partial dentures are limited to once in a five year period.\n"
        "OrthodonticS ervices\n"
        "08080 Ortho 50% NIA\n"
        "Delta Dental pays for crowns based on the seat/delivery date of the permanent appliance.\n"
    )

    def test_later_printout_pages_are_read(self):
        text = self.TEXT
        self.assertEqual(imagen_row_form._dd_toolkit_code_percent(text, "D0210"), "100%")
        self.assertEqual(imagen_row_form._dd_toolkit_code_percent(text, "D2391"), "80%")
        self.assertEqual(imagen_row_form._dd_toolkit_code_percent(text, "D0120"), "100%")
        self.assertEqual(
            imagen_row_form._dd_toolkit_section_notes(text, "Minor Restorative"),
            ["Posterior composite resin restorations are covered services."],
        )
        self.assertTrue(
            imagen_row_form._dd_toolkit_paid_at_prep_or_seat(text).startswith(
                "Delta Dental pays"
            )
        )
        self.assertEqual(imagen_row_form._dd_toolkit_missing_tooth_clause(text), "No MTC")

    def test_header_inside_headed_section_is_not_read_twice(self):
        text = (
            "Benefit Breakdown\nDiagnostic % Waiting Period Met Date\n"
            "D0120 Oral Exam 100% N/A\nmbb Page 1\n"
            "Patient Name: A B Client/Sub-Client#: 1-1 Relationship: SELF\n"
            "Preventive\nD1110 Cleaning 100% NIA\n"
        )
        self.assertEqual(len(imagen_row_form._dd_toolkit_benefit_breakdown_blocks(text)), 1)

    def test_breakdown_pages_after_member_details_are_ocr_again(self):
        def page(text):
            return [{"text": word} for word in text.split()]

        pages = {
            0: page("Benefit Breakdown Diagnostic"),
            3: page("All Family Members Member Alternate ID: 1"),
            7: page("Patient Name: A Client/Sub-Client#: 1 Preventive"),
            8: page("Patient Name: A Client/Sub-Client#: 1 Prosthodontics"),
        }
        self.assertEqual(
            imagen_row_form._dd_toolkit_breakdown_page_indexes(pages), {0, 7, 8}
        )



class DdInsUnrecognizedCodeTest(unittest.TestCase):
    def test_has_code_skips_tab_list(self):
        has = imagen_row_form._dd_ins_has_code
        self.assertFalse(has("D8080 D8090 D910 D9223 D9230 D9310\n", "D8080"))
        self.assertTrue(has("D8080 D8090 D910 D9223\n08080\nComments\n", "D8080"))

    def test_comments_on_next_page(self):
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 6 * len(text), "top": top, "bottom": top + 7}

        page1 = [word("09310", 30, 400), word("100%", 500, 400), word("09944", 30, 560)]
        page2 = [
            word("21/12/2026,", 24, 17), word("05:05", 69, 17), word("Eligibility", 434, 17),
            word("Comments", 30, 40),
            word("This", 30, 55), word("procedure", 60, 55), word("code", 120, 55),
            word("could", 150, 55), word("not", 185, 55), word("be", 210, 55),
            word("recognized.", 228, 55),
            word("1", 30, 80),
            word("Amount", 30, 95), word("does", 80, 95), word("not", 110, 95),
            word("apply", 135, 95), word("to", 170, 95), word("deductible", 185, 95),
        ]
        self.assertEqual(
            imagen_row_form._dd_ins_procedure_comments([page1, page2], "D9944"),
            "This procedure code could not be recognized.",
        )



class DdInsOrthoDeductibleTest(unittest.TestCase):
    @staticmethod
    def _table(rows):
        def word(text, x0, top):
            return {"text": text, "x0": x0, "x1": x0 + 6 * len(text), "top": top, "bottom": top + 7}

        words = [
            word("Type", 40, 100), word("Treatment", 200, 100), word("type", 250, 100),
            word("Network", 380, 100), word("Amount", 540, 100),
            word("Used", 600, 100), word("Remaining", 650, 100),
        ]
        top = 120
        for type_name, treatments in rows:
            for i, part in enumerate(type_name.split()):
                words.append(word(part, 40 + 40 * i, top))
            for treatment in treatments:
                words.append(word(treatment, 200, top))
                top += 14
            top += 6
        return [words]

    def test_deductible_listing_orthodontics(self):
        pages = self._table([("Carryover Individual Deductible", ["Diagnostic", "Orthodontics"])])
        text = "Deductibles\nCarryover Individual Deductible Diagnostic PPO $50.00 $50.00 $0.00\n"
        self.assertEqual(
            imagen_row_form._dd_ins_ortho_deductible(text, pages),
            "Ded Apply to Ortho - Deductible $50.00 & Remaining $0.00",
        )
        # The Family row prints first; the Individual one is used.
        pages = self._table([("Calendar Family Deductible", ["Orthodontics"]),
                             ("Calendar Individual Deductible", ["Orthodontics"])])
        family = "Deductibles\nCalendar Family Deductible Diagnostic PPO $300.00 $100.00 $200.00\n"
        both = family + "Calendar Individual Deductible Diagnostic PPO $100.00 $100.00 $0.00\n"
        self.assertEqual(imagen_row_form._dd_ins_ortho_deductible(both, pages),
                         "Ded Apply to Ortho - Deductible $100.00 & Remaining $0.00")
        self.assertEqual(imagen_row_form._dd_ins_ortho_deductible(family, pages),
                         "Ded Apply to Ortho - Family Deductible $300.00 & Remaining $200.00")
        self.assertEqual(imagen_row_form._dd_ins_ortho_deductible("Deductibles\n", pages),
                         "Ded Apply to Ortho")

    def test_no_deductible_for_ortho(self):
        pages = self._table([("Calendar Individual Deductible", ["Diagnostic", "Periodontics"])])
        text = "Deductibles\nCalendar Individual Deductible Diagnostic PPO $50.00 $0.00 $50.00\n"
        self.assertEqual(
            imagen_row_form._dd_ins_ortho_deductible(text, pages), "No Ded for Ortho"
        )
        self.assertEqual(imagen_row_form._dd_ins_ortho_deductible("", pages), "")

    def test_lifetime_ortho_deductible_amount(self):
        pages = self._table([
            ("Calendar Individual Deductible", ["Diagnostic"]),
            ("Lifetime Individual Deductible", ["Orthodontics"]),
        ])
        text = (
            "Deductibles\nCalendar Individual Deductible Diagnostic PPO $50.00 $0.00 $50.00\n"
            "Lifetime Individual Deductible Orthodontics PPO $100.00 $0.00 $100.00\n"
        )
        self.assertEqual(
            imagen_row_form._dd_ins_ortho_deductible(text, pages),
            "Ded Apply to Ortho - Lifetime Deductible $100.00 & Remaining $100.00",
        )


    def test_carryover_individual_deductible(self):
        text = (
            "Deductibles\nType Treatment type Network Amount Used Remaining\n"
            "Carryover Individual Deductible Diagnostic Delta Dental PPO Dentist "
            "$50.00 $50.00 $0.00\n"
        )
        self.assertEqual(imagen_row_form._dd_ins_individual_deductible(text), "$50.00")
        self.assertEqual(
            imagen_row_form._dd_ins_individual_deductible(text, "remaining"), "$0.00"
        )
        pages = self._table([("Carryover Individual Deductible", ["Diagnostic", "Orthodontics"])])
        self.assertEqual(
            imagen_row_form._dd_ins_plan_fields(text, pages)["deductible_applies_to"],
            "Diagnostic, Orthodontics",
        )

class DdInsArestinFromD4381Test(unittest.TestCase):
    def _extract(self, text):
        with mock.patch.object(
            imagen_row_form, "_read_pdf_text_and_words", return_value=(text, [], [[]])
        ), mock.patch.object(
            imagen_row_form, "_ocr_image_only_pages_words", return_value=("", {})
        ):
            return imagen_row_form.extract_dd_ins_fields_from_pdf_bytes(b"")[1]

    def test_unrecognized_d4381_is_not_covered_even_when_d4341_is(self):
        found = self._extract(
            "D4341 75%\nD4381\nComments\nThis procedure code could not be recognized.\n"
        )
        self.assertEqual(found["arestin_d4381"], "Not Covered")
        self.assertEqual(found["arestin_d4381_limitations"], "Not Covered")

    def test_d4341_used_when_d4381_not_printed(self):
        found = self._extract("D4341 75%\n")
        self.assertEqual(found["arestin_d4381"], "Covered")

    def test_d7953_printed_without_a_percentage_is_not_covered(self):
        found = self._extract("D7953\nComments\nThis procedure code could not be recognized.\n")
        self.assertEqual(found["bone_graft_d7953"], "Not Covered")
        self.assertEqual(self._extract("D7953 100%\n")["bone_graft_d7953"], "100%")
        self.assertEqual(self._extract("D4341 75%\n")["bone_graft_d7953"], "-")

    def test_unrecognized_d1351_sealants_dash(self):
        found = self._extract("D1351\nComments\nThis procedure code could not be recognized.\n")
        self.assertEqual(found["sealants_d1351"], "-")


if __name__ == "__main__":
    unittest.main()
