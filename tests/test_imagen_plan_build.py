"""The plan build text file. All values are made up."""

import os
import sys
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import imagen_row_form as form  # noqa: E402
from imagen_plan_build import PLAN_BUILD, plan_build_text  # noqa: E402


class PlanBuildTest(unittest.TestCase):
    def test_fields_exist_on_the_form(self):
        for label, keys in PLAN_BUILD:
            for key in keys:
                self.assertIn(key, form.ALL_FORM_FIELD_KEYS, label)

    def test_lines(self):
        text = plan_build_text({
            "preventative_subject_to_annual_max": "No", "waiting_periods": "Yes -\n Major",
            "bone_graft_d7953": "80", "bone_graft_d7953_limitations": "1 per lifetime",
            "orthodontics_coverage": "50%", "payer_id": "00123", "patient_name": "Doe, Jane",
        })
        self.assertTrue(text.endswith("\r\n"))
        self.assertEqual(text.splitlines(), [
            "Does Max Apply to Preventative: No",
            "Deductible Applies to:",
            "Waiting Period Applies: Yes - Major",
            "Coordination of Benefits:",
            "FMX/Pano Shared freq?:",
            "Prophy Child Age Limit:",
            "Sealants (D1351) Perm Molars only?:",
            "Fillings Downgrade(D2391):",
            "SRP (D4341/D4342) How many quads allowed in one day?:",
            "D4910 combined with D1110?:",
            "(Gingival Inflammation) D4346 combined with D1110?:",
            "D7953: 80%, 1 per lifetime",
            "Crowns Downgrade:",
            "Paid on Prep or Seat Date?:",
            "Missing Tooth Clause:",
            "Payer ID#: 00123",
            "Ortho Coverage: 50%",
            "Payment Frequency:",
            "Date Plan Updated:",
            "Updated By:",
        ])

    def test_not_covered_is_written_once(self):
        text = plan_build_text({
            "bone_graft_d7953": "Not Covered", "bone_graft_d7953_limitations": "Not Covered",
        })
        self.assertIn("D7953: Not Covered\r\n", text)
        self.assertEqual(len(plan_build_text({}).splitlines()), len(PLAN_BUILD))


if __name__ == "__main__":
    unittest.main()
